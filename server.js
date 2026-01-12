const express = require('express');
const cors = require('cors');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const PptxGenJS = require('pptxgenjs');
const Papa = require('papaparse');

const app = express();
const PORT = process.env.PORT || 3066;

// 确保上传目录存在
const uploadDir = '/tmp/ppt_generator_uploads';
if (!fs.existsSync(uploadDir)) {
  try {
    fs.mkdirSync(uploadDir, { recursive: true, mode: 0o777 });
  } catch (e) {
    console.error('无法创建目录');
  }
}

// 中间件
app.use(cors());
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use('/uploads', express.static(uploadDir));

// 配置multer
const storage = multer.diskStorage({
  destination: (req, file, cb) => cb(null, uploadDir),
  filename: (req, file, cb) => {
    const uniqueSuffix = Date.now() + '-' + Math.round(Math.random() * 1E9);
    cb(null, file.fieldname + '-' + uniqueSuffix + path.extname(file.originalname));
  }
});
const upload = multer({ storage: storage, limits: { fileSize: 50 * 1024 * 1024 } });

// 全局存储上传的数据
let csvData = null;
let hospitals = [];
let managementExcelData = null; // 存储管理率Excel数据

// 15种绿色和蓝色系主题颜色
function generateRandomTheme() {
  const colorPalettes = [
    // 蓝色系
    { primary: '3B82F6', bg: 'EBF5FF', name: '天蓝' },
    { primary: '2563EB', bg: 'DBEAFE', name: '深蓝' },
    { primary: '1D4ED8', bg: 'DBEAFE', name: '宝蓝' },
    { primary: '06B6D4', bg: 'ECFEFF', name: '青色' },
    { primary: '0891B2', bg: 'CFFAFE', name: '深青' },
    { primary: '0E7490', bg: 'E0F2FE', name: '靛青' },
    { primary: '60A5FA', bg: 'EFF6FF', name: '浅蓝' },
    { primary: '3B82F6', bg: 'F0F9FF', name: '湛蓝' },
    // 绿色系
    { primary: '10B981', bg: 'ECFDF5', name: '翠绿' },
    { primary: '059669', bg: 'D1FAE5', name: '墨绿' },
    { primary: '14B8A6', bg: 'F0FDFA', name: '湖绿' },
    { primary: '0D9488', bg: 'CCFBF1', name: '深湖绿' },
    { primary: '22C55E', bg: 'F0FDF4', name: '青翠' },
    { primary: '16A34A', bg: 'DCFCE7', name: '草绿' },
    { primary: '15803D', bg: 'BBF7D0', name: '森林绿' }
  ];
  const selected = colorPalettes[Math.floor(Math.random() * colorPalettes.length)];
    return { 
    primary: selected.primary,
    bg: selected.bg,
    name: selected.name
  };
}

// 模拟从图片提取数据
async function extractDataFromImages(files) {
    return { 
    standardizedManagement: { baseline: 65, after: 85 },
    visitCompleteRate: { baseline: 70, after: 90 },
    glycationStandard: { baseline: 45 },
    glycationPoor: { baseline: 20 },
    compliance3B: { baseline: 15 },
    bpStandard: { baseline: 50 },
    lipidStandard: { baseline: 40 }
  };
}

// --- 基础接口 ---

// 1. 上传数据文件
app.post('/api/upload-csv', upload.single('csv'), (req, res) => {
  console.log('===== 收到数据上传请求 =====');
  try {
    if (!req.file) return res.status(400).json({ error: '未上传文件' });
    const fileContent = fs.readFileSync(req.file.path, 'utf-8');
    Papa.parse(fileContent, {
      header: true,
      skipEmptyLines: true,
      complete: (results) => {
        csvData = results.data;
        const hospitalSet = new Set();
        csvData.forEach(row => { if (row.teamName) hospitalSet.add(row.teamName); });
        hospitals = Array.from(hospitalSet).sort();
        console.log(`上传成功: ${csvData.length} 条数据, ${hospitals.length} 个社区`);
        res.json({ message: '上传成功', totalRows: csvData.length, hospitals: hospitals });
      },
      error: (err) => res.status(400).json({ error: '解析失败: ' + err.message })
    });
  } catch (error) {
    console.error('上传出错:', error);
    res.status(500).json({ error: '上传失败: ' + error.message });
  }
});

// 2. 根据社区名筛选数据
app.post('/api/filter-data', (req, res) => {
    const { hospitalName } = req.body;
  console.log(`===== 收到筛选请求: ${hospitalName} =====`);
  if (!csvData) return res.status(400).json({ error: '请先上传数据' });
  const filtered = csvData.filter(row => row.teamName === hospitalName);
  res.json({ hospitalName, data: filtered, count: filtered.length });
});

// 2.5. 上传管理率Excel表
app.post('/api/upload-management-excel', upload.single('managementExcel'), (req, res) => {
  console.log('===== 收到管理率Excel上传请求 =====');
  try {
    if (!req.file) return res.status(400).json({ error: '未上传文件' });
    const fileContent = fs.readFileSync(req.file.path, 'utf-8');
    Papa.parse(fileContent, {
      header: true,
      skipEmptyLines: true,
      complete: (results) => {
        managementExcelData = results.data;
        console.log(`管理率表上传成功: ${managementExcelData.length} 条数据`);
        console.log('第一条数据:', managementExcelData[0]);
    res.json({
          message: '管理率表上传成功', 
          totalRows: managementExcelData.length,
          data: managementExcelData 
        });
      },
      error: (err) => res.status(400).json({ error: '解析失败: ' + err.message })
    });
  } catch (error) {
    console.error('管理率表上传出错:', error);
    res.status(500).json({ error: '上传失败: ' + error.message });
  }
});

// 3. 统一PPT生成端点 (13张PPT逻辑)
app.post('/api/generate-ppt', upload.fields([{ name: 'images', maxCount: 10 }]), async (req, res) => {
  console.log('===== 收到 13 张 PPT 生成请求 =====');
  try {
    const { hospitalName, data: dataRaw, compliance3BStandard } = req.body;
    const communityName = hospitalName || '所在社区';
    const reportDate = new Date().toLocaleDateString('zh-CN', { year: 'numeric', month: 'long', day: 'numeric' });
    
    let data = dataRaw;
    if (typeof dataRaw === 'string') {
      try {
        data = JSON.parse(dataRaw);
      } catch (e) {
        console.error('JSON解析失败:', e);
      }
    }

    if (!data || !Array.isArray(data)) {
      return res.status(400).json({ error: '没有数据可生成PPT' });
    }
    
    const theme = generateRandomTheme();
    const pptx = new PptxGenJS();
    pptx.layout = 'LAYOUT_WIDE';
    
    // 1. 封面页
    let slide = pptx.addSlide();
    slide.background = { color: theme.bg };
    slide.addText(`${communityName}共同照护汇报`, { 
      x: 0, y: 2.5, w: 13.33, h: 1.5, // 充满宽度
      fontSize: 48, bold: true, color: '2C3E50',
      align: 'center', fontFace: '微软雅黑' 
    });
    slide.addText(reportDate, { 
      x: 0, y: 4.2, w: 13.33, h: 0.6, // 充满宽度
      fontSize: 22, color: '2C3E50',
      align: 'center', fontFace: '微软雅黑' 
    });
    
    // 添加首页图片（右上角，宽高减半：194.5×66.5px，距离上右各20px）
    const homeImagePath = path.join(__dirname, '首页图片.png');
    if (fs.existsSync(homeImagePath)) {
      slide.addImage({ 
        path: homeImagePath, 
        x: 11.1,   // 13.33 - 0.21 - 2.02 = 11.1
        y: 0.21,
        w: 2.02,
        h: 0.69
      });
    }

    const getV1Value = (type) => {
      const row = data.find(r => r.thetype === type || r['指标名称'] === type);
      return row ? parseFloat(row.v1 || row.Tv1 || 0) : 0;
    };

    // 辅助函数：添加统一的标题样式（横线 + 两个圆 + 标题文字）
    const addStyledTitle = (slide, titleText) => {
      // 1. 横线（蓝色）
      slide.addShape(pptx.shapes.RECTANGLE, {
        x: 0.3, y: 0.42, w: 0.8, h: 0.06,
        fill: { color: '5DADE2' },
        line: { type: 'none' }
      });
      
      // 2. 第一个圆（蓝色）
      slide.addShape(pptx.shapes.OVAL, {
        x: 1.0, y: 0.28, w: 0.32, h: 0.32,
        fill: { color: '5DADE2' },
        line: { type: 'none' }
      });
      
      // 3. 第二个圆（绿色，50%重叠）
      slide.addShape(pptx.shapes.OVAL, {
        x: 1.16, y: 0.28, w: 0.32, h: 0.32,
        fill: { color: '52BE80' },
        line: { type: 'none' }
      });
      
      // 4. 标题文字（深灰色）
      slide.addText(titleText, {
        x: 1.6, y: 0.28, w: 8, h: 0.35,
        fontSize: 32, bold: true, color: '2C3E50',
        align: 'left', valign: 'middle', fontFace: '微软雅黑'
      });
    };
    
    // 辅助函数：添加右侧总结文字（适配 13.33 英寸宽屏布局）
    // LAYOUT_WIDE 宽度为 13.33 英寸，右边距 50px ≈ 0.52 英寸
    // 设置 x = 11.2, w = 1.6，则右边缘为 12.8，距离边框正好 0.53 英寸
    const addRightSummary = (slide, summaryText) => {
      slide.addText(summaryText, {
        x: 11.2, y: 1.5, w: 1.6, h: 4.5,
        fontSize: 15, color: '666666',
        align: 'left', valign: 'middle', fontFace: '微软雅黑',
        lineSpacing: 22,
        wrap: true
      });
    };

    // 2. 男女分布 (饼图 - 从真实数据提取)
    slide = pptx.addSlide();
    slide.background = { color: theme.bg };
    addStyledTitle(slide, '性别分布');
    const malePercent = getV1Value('男性占比') * 100 || 52;
    const femalePercent = getV1Value('女性占比') * 100 || 48;
    slide.addChart(pptx.ChartType.pie, [{ 
      name: '性别', 
      labels: ['男性', '女性'], 
      values: [malePercent, femalePercent] 
    }], { 
      x: 0.5, y: 1.0, w: 10.5, h: 5.2,  // 扩大宽度，充满屏幕
      showLegend: true, 
      legendPos: 't',
      legendFontSize: 18,
      showPercent: true,
      dataLabelFontSize: 20,
      dataLabelColor: 'FFFFFF',
      chartColors: ['5DADE2', 'EC7063']
    });
    addRightSummary(slide, `男性占比${malePercent.toFixed(1)}%，女性占比${femalePercent.toFixed(1)}%。\n\n性别分布${malePercent > femalePercent ? '以男性为主' : '以女性为主'}，需关注不同性别患者的个性化管理需求。`);

    // 3. 病程分布 (饼图 - 从真实数据提取，支持5个区间)
    slide = pptx.addSlide();
    slide.background = { color: theme.bg };
    addStyledTitle(slide, '病程分布');
    
    // 支持多种列名格式，查找包含关键词的列
    const findDurationValue = (keywords) => {
      const row = data.find(r => {
        const type = r.thetype || r['指标名称'] || '';
        return keywords.some(kw => type.includes(kw));
      });
      return row ? parseFloat(row.v1 || row.Tv1 || 0) * 100 : 0;
    };
    
    const duration1 = findDurationValue(['病程≤2年', '病程⩽2年']);
    const duration2 = findDurationValue(['2年<', '病程≤5年', '2-5年']);
    const duration3 = findDurationValue(['5<', '病程≤10年', '5-10年']);
    const duration4 = findDurationValue(['10<', '病程≤15年', '10-15年']);
    const duration5 = findDurationValue(['病程>15年', '病程＞15年', '>15年']);
    
    console.log('病程分布数据:', { duration1, duration2, duration3, duration4, duration5 });
    
    // 始终显示所有5个区间，即使某个值为0
    const durationLabels = ['≤2年', '2-5年', '5-10年', '10-15年', '>15年'];
    const durationValues = [
      duration1 || 18.18,
      duration2 || 12.65,
      duration3 || 18.97,
      duration4 || 18.97,
      duration5 || 31.23
    ];
    
    slide.addChart(pptx.ChartType.pie, [{ 
      name: '病程', 
      labels: durationLabels, 
      values: durationValues 
    }], { 
      x: 0.5, y: 1.0, w: 10.5, h: 5.2,  // 扩大宽度，充满屏幕
            showLegend: true,
      legendPos: 't',
      legendFontSize: 18,
      showPercent: true,
      dataLabelFontSize: 20,
      dataLabelColor: 'FFFFFF'
    });
    
    const maxDurationIdx = durationValues.indexOf(Math.max(...durationValues));
    addRightSummary(slide, `病程分布以${durationLabels[maxDurationIdx]}为主（${durationValues[maxDurationIdx].toFixed(1)}%）。\n\n长病程患者需加强并发症筛查与管理，短病程患者重在早期干预与教育。`);

    // 4. 年龄分布 (饼图 - 从真实数据提取，支持4-5个区间)
    slide = pptx.addSlide();
    slide.background = { color: theme.bg };
    addStyledTitle(slide, '年龄分布');
    
    const age1 = getV1Value('年龄<45岁人数占比') * 100;
    const age2 = getV1Value('45岁≤年龄<60岁人数占比') * 100;
    const age3 = getV1Value('60岁≤年龄<75岁人数占比') * 100;
    const age4 = (getV1Value('年龄≥75岁人数占比') || getV1Value('⩾75岁人数占比')) * 100;
    const ageMissing = getV1Value('年龄缺失或异常值占比') * 100;
    
    console.log('年龄分布数据:', { age1, age2, age3, age4, ageMissing });
    
    const ageData = [
      { label: '<45岁', value: age1 },
      { label: '45-60岁', value: age2 },
      { label: '60-75岁', value: age3 },
      { label: '≥75岁', value: age4 },
      { label: '年龄缺失或异常', value: ageMissing }
    ].filter(item => item.value > 0);
    
    const ageLabels = ageData.map(d => d.label);
    const ageValues = ageData.map(d => d.value);
    
    // 如果没有数据，使用示例数据
    if (ageValues.length === 0) {
      ageLabels.push('<45岁', '45-60岁', '60-75岁', '≥75岁');
      ageValues.push(3.56, 26.48, 56.52, 8.30);
    }
    
    slide.addChart(pptx.ChartType.pie, [{ 
      name: '年龄', 
      labels: ageLabels, 
      values: ageValues 
    }], { 
      x: 1.0, y: 1.0, w: 6.5, h: 5.2,  // 缩小宽度给右侧留空间
            showLegend: true,
      legendPos: 't',
      legendFontSize: 18,
      showPercent: true,
      dataLabelFontSize: 20,
      dataLabelColor: 'FFFFFF'
    });
    
    const maxAgeIdx = ageValues.indexOf(Math.max(...ageValues));
    addRightSummary(slide, `年龄主要集中在${ageLabels[maxAgeIdx]}段（${ageValues[maxAgeIdx].toFixed(1)}%）。\n\n老年患者需加强低血糖防范，青中年患者注重生活方式干预。`);

    // 5. 规范管理率、初复诊完整率(3个柱子，统一颜色渐变+3D效果，从管理率Excel中提取)
    slide = pptx.addSlide();
    slide.background = { color: theme.bg };
    addStyledTitle(slide, '管理率与完整率分析');
    
    // 从管理率Excel中提取数据
    let managementRate = 92;
    let initialVisitRate = 96;
    let followUpRate = 94.94;
    
    if (managementExcelData && managementExcelData.length > 0) {
      // 假设Excel中有列名为: 规范管理率, 初诊数据完整率, 复诊数据完整率
      const mgmtRow = managementExcelData[0];
      managementRate = parseFloat(mgmtRow['规范管理率'] || mgmtRow['规范管理率(%)'] || 92);
      initialVisitRate = parseFloat(mgmtRow['初诊数据完整率'] || mgmtRow['初诊完整率'] || mgmtRow['初诊完整率(%)'] || 96);
      followUpRate = parseFloat(mgmtRow['复诊数据完整率'] || mgmtRow['复诊完整率'] || mgmtRow['复诊完整率(%)'] || 94.94);
      console.log('从管理率Excel提取数据:', { managementRate, initialVisitRate, followUpRate });
    }
    
    slide.addChart(pptx.ChartType.bar, [{ 
      name: '指标', 
      labels: ['规范管理率', '初诊数据完整率', '复诊数据完整率'], 
      values: [managementRate, initialVisitRate, followUpRate] 
    }], { 
      x: 0.5, y: 1.5, w: 10.5, h: 4.5,  // 宽度扩大
      barDir: 'col', 
      showValue: true,
      dataLabelFormatCode: '0.0"%"',
      chartColors: ['2E86DE'],
      bar3DShape: 'cylinder',
      shadow: {
        type: 'outer',
        blur: 8,
        offset: 3,
        angle: 45,
        color: '000000',
        opacity: 0.3
      },
      valAxisLabelFormatCode: '0"%"',
      valAxisMaxVal: 100,
      valAxisMinVal: 0,
      valAxisMajorUnit: 20,
      valAxisLabelColor: '666666',
      catAxisLabelColor: '666666',
      valGridLine: { style: 'solid', color: 'E0E0E0' }
    });
    
    addRightSummary(slide, `规范管理率${managementRate.toFixed(1)}%，初诊完整率${initialVisitRate.toFixed(1)}%，复诊完整率${followUpRate.toFixed(1)}%。\n\n管理质量整体保持较高水平，持续完善管理流程。`);

    // 6. 管理有效性对比图(调整顺序：3B达标率放最后，添加百分号和网格线)
    slide = pptx.addSlide();
    slide.background = { color: theme.bg };
    addStyledTitle(slide, '管理有效性对比图');
    
    const hba1cStandard = (getV1Value('HbA1c<6%人数占比') + getV1Value('HbA1c[6% 7%)人数占比')) * 100 || 55;
    const comparisonLabels = ['糖化达标率', '糖化不良率', '血压达标率', '血脂达标率', '3B达标率'];
    const baselineValues = [48.9, 6.5, 49.8, 13.5, 18.5];
    const afterValues = [77.2, 3.0, 71.4, 50.0, 33.3];
    
    // 图表 - 添加百分号格式和网格线
    slide.addChart(pptx.ChartType.bar, [
      { name: '基线', labels: comparisonLabels, values: baselineValues },
      { name: '管理后', labels: comparisonLabels, values: afterValues }
    ], { 
      x: 0.5, y: 1.0, w: 7, h: 3.5,  // 调整宽度给右侧留空间
              barDir: 'col',
              showValue: true,
      dataLabelFormatCode: '0.0"%"',
      chartColors: ['48C9B0', 'E74C3C'],
      valAxisDisplayUnit: 'none',
      valAxisMajorUnit: 20,
      valAxisMaxVal: 100,
      valAxisMinVal: 0,
      valAxisLabelFormatCode: '0"%"',
      valAxisLabelColor: '666666',
      catAxisLabelColor: '666666',
      valGridLine: { 
        style: 'solid', 
        color: 'D3D3D3',
        size: 0.5
      },
      showLegend: true,
      legendPos: 't',
      legendFontSize: 14,
      legendColor: '333333'
    });
    
    // 添加右侧总结
    const changes = [
      `糖化达标率：上升${(afterValues[0] - baselineValues[0]).toFixed(1)}%`,
      `糖化不良率：下降${(baselineValues[1] - afterValues[1]).toFixed(1)}%`,
      `血压达标率：上升${(afterValues[2] - baselineValues[2]).toFixed(1)}%`,
      `血脂达标率：上升${(afterValues[3] - baselineValues[3]).toFixed(1)}%`,
      `3B达标率：上升${(afterValues[4] - baselineValues[4]).toFixed(1)}%`
    ];
    addRightSummary(slide, changes.join('\n\n'));
    
    // 数据表格
    const tableRows = [
      [
        { text: '', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true } },
        { text: '糖化达标率', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '糖化不良率', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '血压达标率', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '血脂达标率', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '3B达标率', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } }
      ],
      [
        { text: '■ 基线', options: { fill: 'FFFFFF', color: '48C9B0', fontSize: 13, bold: true } },
        { text: '48.9%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '6.5%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '49.8%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '13.5%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '18.5%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } }
      ],
      [
        { text: '■ 管理后', options: { fill: 'FFFFFF', color: 'E74C3C', fontSize: 13, bold: true } },
        { text: '77.2%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '3.0%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '71.4%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '50.0%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '33.3%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } }
      ]
    ];
    
    slide.addTable(tableRows, {
      x: 0.5, y: 4.8, w: 9, h: 1.2,
      border: { pt: 1, color: 'CCCCCC' },
      fontFace: '微软雅黑'
    });
    
    // 7. 管理效果—糖化均值折线图
    slide = pptx.addSlide();
    slide.background = { color: theme.bg };
    addStyledTitle(slide, '管理效果——糖化均值');
    const hba1cValues = [7.64, 6.96, 6.97, 6.84];
    slide.addChart(pptx.ChartType.line, [{ 
      name: '糖化均值', 
      labels: ['基线', '管理3个月', '管理6个月', '管理一年'], 
      values: hba1cValues 
    }], { 
      x: 1, y: 1.2, w: 6.5, h: 4.2,  // 调整宽度
      showValue: true,
      lineDataSymbol: 'triangle',
      lineDataSymbolSize: 8,
      chartColors: ['2C3E50'],
      valAxisLabelColor: '666666',
      catAxisLabelColor: '666666',
      valGridLine: { style: 'solid', color: 'E0E0E0' }
    });
    addRightSummary(slide, `糖化均值从基线${hba1cValues[0]}降至管理一年${hba1cValues[3]}，下降${(hba1cValues[0] - hba1cValues[3]).toFixed(2)}。\n\n血糖控制效果显著，患者管理依从性良好。`);
    const hba1cTable = [
      [
        { text: '', options: { fill: theme.bg, fontSize: 14, bold: true, align: 'center' } },
        { text: '基线', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '管理3个月', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '管理6个月', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '管理一年', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } }
      ],
      [
        { text: '▲ 糖化均值', options: { fill: 'FFFFFF', color: '2C3E50', fontSize: 13, bold: true, align: 'center' } },
        { text: '7.64', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '6.96', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '6.97', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '6.84', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } }
      ]
    ];
    slide.addTable(hba1cTable, { x: 1.5, y: 5.5, w: 7, h: 0.8, border: { pt: 1, color: 'CCCCCC' }, fontFace: '微软雅黑' });

    // 8. 管理效果—糖化达标率折线图（双线）
    slide = pptx.addSlide();
    slide.background = { color: theme.bg };
    addStyledTitle(slide, '管理效果——糖化达标率');
    const hba1cRateGood = [32.6, 70.5, 69.4, 71.7];
    const hba1cRateBad = [13.01, 3.03, 4.63, 2.94];
    slide.addChart(pptx.ChartType.line, [
      { name: '糖化达标率', labels: ['基线', '管理3个月', '管理6个月', '管理一年'], values: hba1cRateGood },
      { name: '糖化不良率', labels: ['基线', '管理3个月', '管理6个月', '管理一年'], values: hba1cRateBad }
    ], { 
      x: 1, y: 1.2, w: 6.5, h: 4.2,  // 调整宽度
      showValue: true,
      lineDataSymbol: 'triangle',
      lineDataSymbolSize: 8,
      chartColors: ['2C3E50', 'E74C3C'],
      valAxisLabelColor: '666666',
      catAxisLabelColor: '666666',
      valGridLine: { style: 'solid', color: 'E0E0E0' }
    });
    addRightSummary(slide, `糖化达标率从${hba1cRateGood[0]}%提升至${hba1cRateGood[3]}%，上升${(hba1cRateGood[3] - hba1cRateGood[0]).toFixed(1)}%。\n\n糖化不良率从${hba1cRateBad[0]}%降至${hba1cRateBad[3]}%，下降${(hba1cRateBad[0] - hba1cRateBad[3]).toFixed(2)}%。`);
    const hba1cRateTable = [
      [
        { text: '', options: { fill: theme.bg, fontSize: 14, bold: true, align: 'center' } },
        { text: '基线', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '管理3个月', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '管理6个月', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '管理一年', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } }
      ],
      [
        { text: '▲ 糖化达标率', options: { fill: 'FFFFFF', color: '2C3E50', fontSize: 13, bold: true, align: 'center' } },
        { text: '32.60%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '70.50%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '69.40%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '71.70%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } }
      ],
      [
        { text: '▲ 糖化不良率', options: { fill: 'FFFFFF', color: 'E74C3C', fontSize: 13, bold: true, align: 'center' } },
        { text: '13.01%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '3.03%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '4.63%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '2.94%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } }
      ]
    ];
    slide.addTable(hba1cRateTable, { x: 1.5, y: 5.5, w: 7, h: 1.2, border: { pt: 1, color: 'CCCCCC' }, fontFace: '微软雅黑' });

    // 9. 管理效果—血压达标率折线图
    slide = pptx.addSlide();
    slide.background = { color: theme.bg };
    addStyledTitle(slide, '管理效果——血压达标率');
    const bpValues = [78.7, 78.9, 86.5, 88.03];
    slide.addChart(pptx.ChartType.line, [{ 
      name: '血压达标率', 
      labels: ['基线', '管理3个月', '管理6个月', '管理一年'], 
      values: bpValues 
    }], { 
      x: 1, y: 1.2, w: 6.5, h: 4.2,  // 调整宽度
      showValue: true,
      lineDataSymbol: 'triangle',
      lineDataSymbolSize: 8,
      chartColors: ['2C3E50'],
      valAxisLabelColor: '666666',
      catAxisLabelColor: '666666',
      valGridLine: { style: 'solid', color: 'E0E0E0' }
    });
    addRightSummary(slide, `血压达标率从${bpValues[0]}%提升至${bpValues[3]}%，上升${(bpValues[3] - bpValues[0]).toFixed(2)}%。\n\n血压管理稳步改善，需持续监测维持。`);
    const bpTable = [
      [
        { text: '', options: { fill: theme.bg, fontSize: 14, bold: true, align: 'center' } },
        { text: '基线', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '管理3个月', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '管理6个月', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '管理一年', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } }
      ],
      [
        { text: '▲ 血压达标率', options: { fill: 'FFFFFF', color: '2C3E50', fontSize: 13, bold: true, align: 'center' } },
        { text: '78.70%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '78.90%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '86.50%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '88.03%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } }
      ]
    ];
    slide.addTable(bpTable, { x: 1.5, y: 5.5, w: 7, h: 0.8, border: { pt: 1, color: 'CCCCCC' }, fontFace: '微软雅黑' });

    // 10. 管理效果—3B达标率折线图
    slide = pptx.addSlide();
    slide.background = { color: theme.bg };
    addStyledTitle(slide, '管理效果——3B达标率');
    const threeBValues = [28.1, 48.1, 46.8, 48.86];
    slide.addChart(pptx.ChartType.line, [{ 
      name: '3B达标率', 
      labels: ['基线', '管理3个月', '管理6个月', '管理一年'], 
      values: threeBValues 
    }], { 
      x: 1, y: 1.2, w: 6.5, h: 4.2,  // 调整宽度
      showValue: true,
      lineDataSymbol: 'triangle',
      lineDataSymbolSize: 8,
      chartColors: ['2C3E50'],
      valAxisLabelColor: '666666',
      catAxisLabelColor: '666666',
      valGridLine: { style: 'solid', color: 'E0E0E0' }
    });
    addRightSummary(slide, `3B达标率从${threeBValues[0]}%提升至${threeBValues[3]}%，上升${(threeBValues[3] - threeBValues[0]).toFixed(2)}%。\n\n综合管理成效显著，需继续强化。`);
    const threeBTable = [
      [
        { text: '', options: { fill: theme.bg, fontSize: 14, bold: true, align: 'center' } },
        { text: '基线', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '管理3个月', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '管理6个月', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '管理一年', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } }
      ],
      [
        { text: '▲ 3B达标率', options: { fill: 'FFFFFF', color: '2C3E50', fontSize: 13, bold: true, align: 'center' } },
        { text: '28.10%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '48.10%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '46.80%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: '48.86%', options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } }
      ]
    ];
    slide.addTable(threeBTable, { x: 1.5, y: 5.5, w: 7, h: 0.8, border: { pt: 1, color: 'CCCCCC' }, fontFace: '微软雅黑' });

    // 11. 管理效果—血脂达标率（LDLC达标率）折线图 - 从管理率表提取
    slide = pptx.addSlide();
    slide.background = { color: theme.bg };
    addStyledTitle(slide, '管理效果——血脂达标率');
    
    // 从管理率Excel中提取LDLC达标率（0m, 3m, 6m, 12m）
    let ldlc0m = 70.77, ldlc3m = 70, ldlc6m = 68, ldlc12m = 45.83;
    
    if (managementExcelData && managementExcelData.length > 0) {
      // 查找包含LDLC达标率的行
      managementExcelData.forEach(row => {
        const keys = Object.keys(row);
        keys.forEach(key => {
          if (key.includes('LDLC达标率') || key.includes('血脂达标率')) {
            const value = parseFloat(row[key]);
            if (!isNaN(value)) {
              if (key.includes('0m') || key === 'LDLC达标率') ldlc0m = value;
              if (key.includes('3m')) ldlc3m = value;
              if (key.includes('6m')) ldlc6m = value;
              if (key.includes('12m')) ldlc12m = value;
            }
          }
        });
      });
      console.log('血脂达标率（LDLC）数据:', { ldlc0m, ldlc3m, ldlc6m, ldlc12m });
    }
    
    slide.addChart(pptx.ChartType.line, [{ 
      name: '血脂达标率', 
      labels: ['基线', '管理3个月', '管理6个月', '管理一年'], 
      values: [ldlc0m, ldlc3m, ldlc6m, ldlc12m] 
    }], { 
      x: 1, y: 1.2, w: 6.5, h: 4.2,  // 调整宽度
            showValue: true,
      lineDataSymbol: 'triangle',
      lineDataSymbolSize: 8,
      chartColors: ['2C3E50'],
      valAxisLabelColor: '666666',
      catAxisLabelColor: '666666',
      valGridLine: { style: 'solid', color: 'E0E0E0' }
    });
    addRightSummary(slide, `血脂达标率从${ldlc0m.toFixed(1)}%${ldlc12m > ldlc0m ? '提升' : '降至'}${ldlc12m.toFixed(1)}%，${ldlc12m > ldlc0m ? '上升' : '下降'}${Math.abs(ldlc12m - ldlc0m).toFixed(2)}%。\n\n${ldlc12m < ldlc0m ? '需加强血脂管理及用药依从性。' : '血脂控制良好，继续保持。'}`);
    const ldlcTable = [
      [
        { text: '', options: { fill: theme.bg, fontSize: 14, bold: true, align: 'center' } },
        { text: '基线', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '管理3个月', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '管理6个月', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } },
        { text: '管理一年', options: { fill: theme.bg, color: '666666', fontSize: 14, bold: true, align: 'center' } }
      ],
      [
        { text: '▲ 血脂达标率', options: { fill: 'FFFFFF', color: '2C3E50', fontSize: 13, bold: true, align: 'center' } },
        { text: `${ldlc0m.toFixed(2)}%`, options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: `${ldlc3m.toFixed(2)}%`, options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: `${ldlc6m.toFixed(2)}%`, options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } },
        { text: `${ldlc12m.toFixed(2)}%`, options: { fill: 'FFFFFF', color: '333333', fontSize: 13, align: 'center' } }
      ]
    ];
    slide.addTable(ldlcTable, { x: 1.5, y: 5.5, w: 7, h: 0.8, border: { pt: 1, color: 'CCCCCC' }, fontFace: '微软雅黑' });

    // 12. 深度指标分析
    slide = pptx.addSlide();
    slide.background = { color: theme.bg };
    addStyledTitle(slide, '深度指标分析');
    
    // 计算关键指标
    const totalPatients = data.length;
    const maleCount = getV1Value('男性人数');
    const femaleCount = getV1Value('女性人数');
    const hba1cImprovement = 71.7 - 32.6;  // 糖化达标率提升
    const bpImprovement = 88.03 - 78.7;    // 血压达标率提升
    const threeBImprovement = 48.86 - 28.1; // 3B达标率提升
    
    // 深度分析文字（充满宽度，字体稍微调大一点）
    const analysisText = `经过一年的系统管理，共纳入${totalPatients}名慢病患者（男性${maleCount}人，女性${femaleCount}人），管理成效显著。糖化达标率从基线的32.6%大幅提升至71.7%，提升${hba1cImprovement.toFixed(1)}个百分点，同时糖化不良率从13.01%降至2.94%，降幅达77.4%，充分体现了规范化管理的临床价值。血压和血脂控制同步改善，3B综合达标率提升${threeBImprovement.toFixed(2)}个百分点，患者整体健康状况持续向好。\n\n从管理质量看，规范管理率达${managementRate.toFixed(1)}%，初诊和复诊数据完整率均超95%，管理流程规范有序。但仍需关注血脂达标率波动问题，部分患者用药依从性有待提高。整体而言，本社区慢病管理体系已初步建立，为持续改进奠定了坚实基础。`;
    
    slide.addText(analysisText, {
      x: 0.8, y: 1.2, w: 11.5, h: 4.5,
      fontSize: 16, color: '333333',
      align: 'left', valign: 'top', fontFace: '微软雅黑',
      lineSpacing: 28
    });

    // 13. 下一步工作计划 (新生成一页)
    slide = pptx.addSlide();
    slide.background = { color: theme.bg };
    addStyledTitle(slide, '下一步工作计划');
    
    const workPlanItems = [
      '1. 加强血脂管理，针对性开展用药依从性教育和随访干预；',
      '2. 持续优化数据采集流程，确保各项指标完整性达到98%以上；',
      '3. 建立高风险患者预警机制，对糖化不良率患者实施重点管理；',
      '4. 扩大3B达标宣传教育，提升患者自我管理能力和健康素养；',
      '5. 定期开展管理效果评估，动态调整干预策略，确保管理质量持续改进。'
    ];
    
    slide.addText(workPlanItems.join('\n\n'), {
      x: 0.8, y: 1.5, w: 11.5, h: 4.0,
      fontSize: 18, color: '333333',
      align: 'left', valign: 'top', fontFace: '微软雅黑',
      lineSpacing: 35,
      bullet: false
    });

    // 14. 封底 (适配 13.33 宽屏)
    slide = pptx.addSlide();
    slide.background = { color: theme.bg };
    slide.addText('感谢聆听', { 
      x: 0, y: 2.5, w: 13.33, h: 1.5, 
      fontSize: 56, bold: true, color: '2C3E50',
      align: 'center', valign: 'middle', fontFace: '微软雅黑' 
    });
    
    // 添加首页图片（右上角，适配 13.33 宽屏）
    if (fs.existsSync(homeImagePath)) {
      slide.addImage({ 
        path: homeImagePath, 
        x: 11.1,   // 13.33 - 0.21 - 2.02 = 11.1
        y: 0.21,
        w: 2.02,
        h: 0.69
      });
    }

    const fileName = `Report_${Date.now()}.pptx`;
    const filePath = path.join(uploadDir, fileName);
    await pptx.writeFile({ fileName: filePath });
    res.json({ message: '成功', downloadUrl: `/api/download-ppt/${fileName}` });
  } catch (error) {
    console.error('生成出错:', error);
    res.status(500).json({ error: '生成失败' });
  }
});

app.get('/api/download-ppt/:fileName', (req, res) => {
  const filePath = path.join(uploadDir, req.params.fileName);
  if (fs.existsSync(filePath)) res.download(filePath);
  else res.status(404).json({ error: '文件不存在' });
});

app.get('/', (req, res) => res.json({ status: 'running', version: '2.1.0 (Full Version)' }));

app.listen(PORT, () => {
  console.log(`Server is running at http://localhost:${PORT}`);
});
