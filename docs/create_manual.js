const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, VerticalAlign, PageNumber, PageBreak, TableOfContents,
  LevelFormat, ExternalHyperlink, UnderlineType
} = require('C:/Users/ATWER/AppData/Roaming/npm/node_modules/docx');
const fs = require('fs');
const path = require('path');

// ===================== 颜色和样式常量 =====================
const COLOR_PRIMARY = '1F5C99';    // 深蓝
const COLOR_SECONDARY = '2E75B6';  // 中蓝
const COLOR_ACCENT = 'E8F0F9';     // 浅蓝背景
const COLOR_WARN_BG = 'FFF3CD';    // 警告黄背景
const COLOR_WARN_BORDER = 'FFC107';
const COLOR_SUCCESS = '28A745';    // 绿色
const COLOR_DANGER = 'DC3545';     // 红色
const COLOR_ORANGE = 'E67E22';     // 橙色
const COLOR_TEXT = '2C3E50';       // 正文深灰
const COLOR_MUTED = '666666';      // 次要灰
const COLOR_TABLE_HEAD = '1F5C99'; // 表头蓝
const COLOR_TABLE_ROW_ODD = 'EBF3FB';
const PAGE_WIDTH_DXA = 11906;      // A4宽
const PAGE_HEIGHT_DXA = 16838;     // A4高
const MARGIN = 1440;               // 1 inch
const CONTENT_WIDTH = PAGE_WIDTH_DXA - 2 * MARGIN; // ~9026

// ===================== 辅助函数 =====================
const cell = (text, opts = {}) => new TableCell({
  borders: opts.borders || {
    top: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' },
    bottom: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' },
    left: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' },
    right: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' },
  },
  width: { size: opts.width || 4513, type: WidthType.DXA },
  shading: opts.shading || {},
  margins: { top: 100, bottom: 100, left: 150, right: 150 },
  verticalAlign: opts.vAlign || VerticalAlign.CENTER,
  columnSpan: opts.span || 1,
  children: Array.isArray(text) ? text : [
    new Paragraph({
      alignment: opts.align || AlignmentType.LEFT,
      children: [new TextRun({
        text: String(text),
        bold: opts.bold || false,
        color: opts.color || COLOR_TEXT,
        size: opts.size || 22,
        font: 'Microsoft YaHei',
      })]
    })
  ]
});

const headerCell = (text, width) => cell(text, {
  width,
  bold: true,
  color: 'FFFFFF',
  size: 22,
  align: AlignmentType.CENTER,
  shading: { fill: COLOR_TABLE_HEAD, type: ShadingType.CLEAR },
});

const bodyCell = (text, width, odd = false, bold = false, color = COLOR_TEXT) => cell(text, {
  width,
  bold,
  color,
  size: 21,
  shading: odd ? { fill: COLOR_TABLE_ROW_ODD, type: ShadingType.CLEAR } : {},
});

const para = (text, opts = {}) => new Paragraph({
  heading: opts.heading,
  alignment: opts.align || AlignmentType.LEFT,
  spacing: { before: opts.spaceBefore || 60, after: opts.spaceAfter || 60, line: 360 },
  numbering: opts.numbering,
  pageBreakBefore: opts.pageBreak || false,
  border: opts.border,
  children: Array.isArray(text) ? text : [
    new TextRun({
      text,
      bold: opts.bold || false,
      italics: opts.italic || false,
      color: opts.color || COLOR_TEXT,
      size: opts.size || 22,
      font: opts.font || 'Microsoft YaHei',
      underline: opts.underline ? { type: UnderlineType.SINGLE } : undefined,
    })
  ]
});

const h1 = (text, pageBreak = false) => new Paragraph({
  heading: HeadingLevel.HEADING_1,
  pageBreakBefore: pageBreak,
  spacing: { before: 300, after: 200 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: COLOR_SECONDARY, space: 4 } },
  children: [new TextRun({ text, bold: true, size: 36, font: 'Microsoft YaHei', color: COLOR_PRIMARY })]
});

const h2 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_2,
  spacing: { before: 240, after: 120 },
  children: [new TextRun({ text, bold: true, size: 28, font: 'Microsoft YaHei', color: COLOR_SECONDARY })]
});

const h3 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_3,
  spacing: { before: 180, after: 80 },
  children: [new TextRun({ text, bold: true, size: 24, font: 'Microsoft YaHei', color: '333333' })]
});

const tip = (text, level = 'info') => {
  const bgMap = { info: COLOR_ACCENT, warn: FFF3CD = 'FFF3CD', note: 'F0FFF0' };
  const iconMap = { info: '💡 提示', warn: '⚠️ 注意', note: '📌 说明' };
  const colorMap = { info: '174B8C', warn: '856404', note: '155724' };
  return new Paragraph({
    spacing: { before: 100, after: 100, line: 360 },
    border: {
      left: { style: BorderStyle.SINGLE, size: 12, color: level === 'warn' ? COLOR_WARN_BORDER : COLOR_SECONDARY, space: 8 }
    },
    shading: { fill: bgMap[level] || COLOR_ACCENT, type: ShadingType.CLEAR },
    children: [
      new TextRun({ text: iconMap[level] + '  ', bold: true, size: 21, font: 'Microsoft YaHei', color: colorMap[level] || '174B8C' }),
      new TextRun({ text, size: 21, font: 'Microsoft YaHei', color: colorMap[level] || '174B8C' })
    ]
  });
};

const bulletItem = (text, level = 0) => new Paragraph({
  numbering: { reference: 'bullets', level },
  spacing: { before: 40, after: 40, line: 340 },
  children: [new TextRun({ text, size: 22, font: 'Microsoft YaHei', color: COLOR_TEXT })]
});

const numItem = (text, ref = 'numbers', level = 0) => new Paragraph({
  numbering: { reference: ref, level },
  spacing: { before: 50, after: 50, line: 340 },
  children: [new TextRun({ text, size: 22, font: 'Microsoft YaHei', color: COLOR_TEXT })]
});

const emptyLine = (sz = 60) => new Paragraph({ spacing: { before: sz, after: sz }, children: [new TextRun('')] });

// ===================== 封面 =====================
const coverSection = () => [
  emptyLine(1200),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 120 },
    children: [new TextRun({ text: '智能文档比对系统', bold: true, size: 72, font: 'Microsoft YaHei', color: COLOR_PRIMARY })]
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 80, after: 80 },
    children: [new TextRun({ text: '（非标装备版）', bold: false, size: 40, font: 'Microsoft YaHei', color: COLOR_SECONDARY })]
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 40, after: 240 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: COLOR_SECONDARY, space: 4 } },
    children: [new TextRun({ text: '用  户  手  册', bold: true, size: 44, font: 'Microsoft YaHei', color: '444444' })]
  }),
  emptyLine(200),
  new Table({
    width: { size: 5400, type: WidthType.DXA },
    columnWidths: [2000, 3400],
    alignment: AlignmentType.CENTER,
    rows: [
      new TableRow({ children: [
        cell('系统地址', { width: 2000, bold: true, color: 'FFFFFF', shading: { fill: COLOR_PRIMARY, type: ShadingType.CLEAR }, align: AlignmentType.CENTER }),
        cell('http://192.168.100.16:15054/', { width: 3400, color: COLOR_TEXT, size: 20 }),
      ]}),
      new TableRow({ children: [
        cell('手册版本', { width: 2000, bold: true, color: 'FFFFFF', shading: { fill: COLOR_PRIMARY, type: ShadingType.CLEAR }, align: AlignmentType.CENTER }),
        cell('V1.0', { width: 3400, color: COLOR_TEXT }),
      ]}),
      new TableRow({ children: [
        cell('发布日期', { width: 2000, bold: true, color: 'FFFFFF', shading: { fill: COLOR_PRIMARY, type: ShadingType.CLEAR }, align: AlignmentType.CENTER }),
        cell('2026年05月', { width: 3400, color: COLOR_TEXT }),
      ]}),
    ]
  }),
  emptyLine(1600),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: '— 仅供内部使用 —', size: 20, font: 'Microsoft YaHei', color: COLOR_MUTED, italics: true })]
  }),
  new Paragraph({ children: [new PageBreak()] }),
];

// ===================== 目录页 =====================
const tocSection = () => [
  h1('目  录'),
  new TableOfContents('目录', { hyperlink: true, headingStyleRange: '1-3' }),
  new Paragraph({ children: [new PageBreak()] }),
];

// ===================== 第一章：系统简介 =====================
const chapter1 = () => [
  h1('第一章  系统简介', false),
  h2('1.1  系统用途'),
  para('智能文档比对系统（非标装备版）是一款专为非标装备制造企业设计的文档审核辅助工具。系统通过内部大语言模型（Qwen3.6-35B），将客户提交的新需求文档与企业标准文档进行智能语义比对，自动识别各需求项是否符合标准，并输出结构化的偏离响应报告。', { spaceAfter: 80, size: 22, lineSpacing: 380 }),
  para('本系统适用于以下典型场景：', { spaceAfter: 60 }),
  bulletItem('技术协议审核：快速识别客户协议与企业标准之间的差异'),
  bulletItem('需求规格比对：将项目需求逐条与标准规格库比对'),
  bulletItem('设备采购文件初筛：在合同评审前完成需求符合性初步核查'),
  bulletItem('技术文件版本比较：不同版本标准文档之间的差异检查'),
  emptyLine(),
  h2('1.2  适用人员'),
  para('本系统适合以下岗位人员使用：', { spaceAfter: 60 }),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [2200, 3000, 3826],
    rows: [
      new TableRow({ children: [
        headerCell('岗位', 2200), headerCell('适用场景', 3000), headerCell('主要使用功能', 3826)
      ]}),
      new TableRow({ children: [
        bodyCell('技术协议工程师', 2200, true), bodyCell('合同评审、技术澄清', 3000, true), bodyCell('文档上传、比对、结果导出', 3826, true)
      ]}),
      new TableRow({ children: [
        bodyCell('项目经理', 2200), bodyCell('方案确认、需求核查', 3000), bodyCell('比对结果查看、历史记录', 3826)
      ]}),
      new TableRow({ children: [
        bodyCell('技术标准管理员', 2200, true), bodyCell('标准库维护与更新', 3000, true), bodyCell('标准文档管理', 3826, true)
      ]}),
      new TableRow({ children: [
        bodyCell('系统管理员', 2200), bodyCell('系统运维与问题排查', 3000), bodyCell('日志查看、参数配置', 3826)
      ]}),
    ]
  }),
  emptyLine(100),
  h2('1.3  系统访问'),
  para('本系统已部署于公司内网服务器，通过浏览器直接访问，无需安装任何客户端软件。', { spaceAfter: 60 }),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [2200, 6826],
    rows: [
      new TableRow({ children: [
        headerCell('项目', 2200), headerCell('说明', 6826)
      ]}),
      new TableRow({ children: [
        bodyCell('访问地址', 2200, true, true), bodyCell('http://192.168.100.16:15054/', 6826, true)
      ]}),
      new TableRow({ children: [
        bodyCell('推荐浏览器', 2200, false, true), bodyCell('Chrome、Microsoft Edge、Firefox（建议使用最新版本）', 6826)
      ]}),
      new TableRow({ children: [
        bodyCell('网络要求', 2200, true, true), bodyCell('需连接公司内网，不支持外网访问', 6826, true)
      ]}),
      new TableRow({ children: [
        bodyCell('账号登录', 2200, false, true), bodyCell('当前版本无需登录，直接访问即可使用', 6826)
      ]}),
    ]
  }),
  emptyLine(60),
  tip('如无法访问系统，请确认已连接公司内网，或联系系统管理员检查服务状态。', 'warn'),
  emptyLine(80),
  h2('1.4  界面总览'),
  para('系统界面由顶部标题栏和四个功能标签页组成：', { spaceAfter: 60 }),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [1800, 2800, 4426],
    rows: [
      new TableRow({ children: [
        headerCell('标签页', 1800), headerCell('功能名称', 2800), headerCell('主要用途', 4426)
      ]}),
      new TableRow({ children: [
        bodyCell('① 文档上传', 1800, true), bodyCell('文档上传与解密', 2800, true), bodyCell('上传新需求文档、标准文档，处理公司加密文件', 4426, true)
      ]}),
      new TableRow({ children: [
        bodyCell('② 文档比对', 1800), bodyCell('智能比对与结果导出', 2800), bodyCell('配置参数、启动比对任务、查看和导出结果', 4426)
      ]}),
      new TableRow({ children: [
        bodyCell('③ 标准文档管理', 1800, true), bodyCell('标准库维护', 2800, true), bodyCell('按机型和版本管理标准需求项库', 4426, true)
      ]}),
      new TableRow({ children: [
        bodyCell('④ 操作历史', 1800), bodyCell('历史记录查询', 2800), bodyCell('查看最近操作记录，回溯历史比对结果', 4426)
      ]}),
    ]
  }),
  emptyLine(100),
  new Paragraph({ children: [new PageBreak()] }),
];

// ===================== 第二章：快速入门 =====================
const chapter2 = () => [
  h1('第二章  快速入门'),
  h2('2.1  首次使用指引'),
  para('如果您是首次使用本系统，建议按照以下步骤完成初始化配置：', { spaceAfter: 80 }),
  h3('步骤一：准备标准文档'),
  para('在开始比对之前，需要先将企业标准文档导入系统标准库。标准文档通常为 Excel 格式（.xlsx），每行对应一条标准需求项。', { spaceAfter: 60, size: 21 }),
  h3('步骤二：上传并同步标准文档'),
  bulletItem('打开浏览器，访问系统地址 http://192.168.100.16:15054/'),
  bulletItem('点击"文档上传"标签页'),
  bulletItem('在"标准文档上传并同步到标准库"区域填写机型（如 X1000）和版本号（如 V1.0）'),
  bulletItem('点击"选择文件"选择标准文档，再点击"上传并同步"'),
  bulletItem('上传完成后进入"标准文档管理"确认条目已正确加载'),
  emptyLine(60),
  h3('步骤三：上传新需求文档'),
  bulletItem('返回"文档上传"标签页'),
  bulletItem('在"新需求文档上传"区域点击"选择文件"，选择需要审核的文档'),
  bulletItem('点击"上传"等待上传完成'),
  bulletItem('点击文件旁的"选择用于比对"按钮，将其设为当前比对文档'),
  emptyLine(60),
  h3('步骤四：执行比对'),
  bulletItem('切换到"文档比对"标签页'),
  bulletItem('确认上方标签显示正确的标准版本和需求文档名称'),
  bulletItem('根据需要调整比对参数（初次使用建议保持默认值）'),
  bulletItem('点击"开始比对"，等待任务完成（通常需要1-5分钟）'),
  emptyLine(60),
  h3('步骤五：查看和下载结果'),
  bulletItem('比对完成后，结果表格自动显示在页面下方'),
  bulletItem('重点关注"判断结果"为"偏离"和"澄清"的条目'),
  bulletItem('点击"导出 XLSX"下载 Excel 格式结果表'),
  bulletItem('点击"下载标注文档"获取带批注的 Word 文档'),
  emptyLine(100),
  h2('2.2  推荐操作流程'),
  para('以下为完整的标准操作流程，适用于日常技术协议审核场景：', { spaceAfter: 80 }),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [900, 2000, 4000, 2126],
    rows: [
      new TableRow({ children: [
        headerCell('步骤', 900), headerCell('操作', 2000), headerCell('说明', 4000), headerCell('所在标签页', 2126)
      ]}),
      new TableRow({ children: [
        bodyCell('1', 900, true, false, COLOR_PRIMARY), bodyCell('上传标准文档', 2000, true), bodyCell('填写机型/版本，上传 Excel 格式标准文档', 4000, true), bodyCell('文档上传', 2126, true)
      ]}),
      new TableRow({ children: [
        bodyCell('2', 900, false, false, COLOR_PRIMARY), bodyCell('确认标准库', 2000), bodyCell('进入标准文档管理确认条目是否正确', 4000), bodyCell('标准文档管理', 2126)
      ]}),
      new TableRow({ children: [
        bodyCell('3', 900, true, false, COLOR_PRIMARY), bodyCell('上传新需求文档', 2000, true), bodyCell('上传 Word/PDF/TXT 格式的客户需求文档', 4000, true), bodyCell('文档上传', 2126, true)
      ]}),
      new TableRow({ children: [
        bodyCell('4', 900, false, false, COLOR_PRIMARY), bodyCell('选择比对文档', 2000), bodyCell('点击需求文档旁的"选择用于比对"', 4000), bodyCell('文档上传', 2126)
      ]}),
      new TableRow({ children: [
        bodyCell('5', 900, true, false, COLOR_PRIMARY), bodyCell('配置比对参数', 2000, true), bodyCell('设置相似度阈值、忠于原文程度和输出粒度', 4000, true), bodyCell('文档比对', 2126, true)
      ]}),
      new TableRow({ children: [
        bodyCell('6', 900, false, false, COLOR_PRIMARY), bodyCell('开始比对', 2000), bodyCell('点击"开始比对"，等待 AI 完成分析', 4000), bodyCell('文档比对', 2126)
      ]}),
      new TableRow({ children: [
        bodyCell('7', 900, true, false, COLOR_PRIMARY), bodyCell('下载结果', 2000, true), bodyCell('导出 Excel 表格和标注 Word 文档', 4000, true), bodyCell('文档比对', 2126, true)
      ]}),
      new TableRow({ children: [
        bodyCell('8', 900, false, false, COLOR_PRIMARY), bodyCell('人工复核', 2000), bodyCell('重点复核"偏离"和"澄清"条目，形成最终意见', 4000), bodyCell('——', 2126)
      ]}),
    ]
  }),
  emptyLine(80),
  tip('自动比对结果仅供参考，最终技术意见仍需由专业工程师人工复核确认。', 'warn'),
  emptyLine(100),
  new Paragraph({ children: [new PageBreak()] }),
];

// ===================== 第三章：功能详解 =====================
const chapter3 = () => [
  h1('第三章  功能详解'),
  h2('3.1  文档上传'),
  h3('3.1.1  新需求文档上传'),
  para('新需求文档是指客户提交的技术要求文档，通常包含对产品功能、性能、环境适应性等方面的具体要求。', { spaceAfter: 60, size: 22 }),
  para('支持的文件格式：', { spaceAfter: 40 }),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [1800, 2600, 4626],
    rows: [
      new TableRow({ children: [
        headerCell('格式', 1800), headerCell('后缀名', 2600), headerCell('说明', 4626)
      ]}),
      new TableRow({ children: [
        bodyCell('Word 文档', 1800, true), bodyCell('.docx', 2600, true), bodyCell('推荐格式，支持段落、表格、列表等结构', 4626, true)
      ]}),
      new TableRow({ children: [
        bodyCell('PDF 文档', 1800), bodyCell('.pdf', 2600), bodyCell('支持文本型 PDF，扫描件可能识别效果有限', 4626)
      ]}),
      new TableRow({ children: [
        bodyCell('纯文本', 1800, true), bodyCell('.txt', 2600, true), bodyCell('最简格式，适合纯文本需求清单', 4626, true)
      ]}),
    ]
  }),
  emptyLine(80),
  para('操作步骤：', { bold: true, spaceAfter: 40 }),
  numItem('在"文档上传"标签页找到"新需求文档上传"区域'),
  numItem('点击"选择文件"按钮，在弹出的文件选择窗口中选择需要比对的文档'),
  numItem('确认文件名显示正确后，点击"上传"按钮'),
  numItem('上传完成后，文件将出现在下方文件列表中'),
  numItem('点击文件旁的"选择用于比对"按钮，将其设定为当前比对文档'),
  emptyLine(80),
  tip('每次只需选择一个新需求文档进行比对。如需更换文档，重新上传并点击"选择用于比对"即可。', 'info'),
  emptyLine(80),
  h3('3.1.2  标准文档上传'),
  para('标准文档是企业内部维护的标准需求条目集合，通常为 Excel 格式，每行对应一条标准技术要求。', { spaceAfter: 60, size: 22 }),
  para('支持的文件格式：', { spaceAfter: 40 }),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [1800, 2600, 4626],
    rows: [
      new TableRow({ children: [
        headerCell('格式', 1800), headerCell('后缀名', 2600), headerCell('说明', 4626)
      ]}),
      new TableRow({ children: [
        bodyCell('Excel 工作表', 1800, true), bodyCell('.xlsx / .xls', 2600, true), bodyCell('推荐格式，系统自动按行解析每条标准需求', 4626, true)
      ]}),
      new TableRow({ children: [
        bodyCell('纯文本', 1800), bodyCell('.txt', 2600), bodyCell('每行一条需求项', 4626)
      ]}),
    ]
  }),
  emptyLine(80),
  para('操作步骤：', { bold: true, spaceAfter: 40 }),
  numItem('在上传区域上方输入"机型"（如：X1000）和"版本号"（如：V2.0）'),
  numItem('这两个字段用于在标准库中定位该文档，请确保填写准确'),
  numItem('点击"选择文件"选择标准 Excel 文档'),
  numItem('点击"上传并同步"按钮'),
  numItem('系统将自动解析文档内容并写入标准库，完成后在标准文档管理页验证'),
  emptyLine(60),
  tip('标准文档更新后，务必重新上传并同步到标准库，再重新进行比对。旧版本标准库不会自动更新。', 'warn'),
  emptyLine(80),
  h3('3.1.3  共享目录文件解密'),
  para('公司内部部分文档可能经过专有加密处理。对于此类文件，系统提供了共享目录解密功能，无需用户手动解密，系统将自动调用内部解密服务完成处理。', { spaceAfter: 60, size: 22 }),
  para('操作方法：', { bold: true, spaceAfter: 40 }),
  bulletItem('在"共享目录文件解密"区域，将加密文件路径粘贴到输入框中'),
  bulletItem('新需求加密文档：填入路径后点击"解密并加载"'),
  bulletItem('标准加密文档：填入路径后点击"解密并同步"'),
  bulletItem('系统将自动完成解密并将文件加载到相应的上传列表中'),
  emptyLine(60),
  tip('共享目录路径格式示例：/home/cutserve/shared/fastgpt/需求文档.docx。如解密失败，请联系管理员检查解密服务和目录权限。', 'note'),
  emptyLine(100),
  h2('3.2  文档比对'),
  h3('3.2.1  比对参数配置'),
  para('在开始比对前，可根据业务需求调整以下三个核心参数：', { spaceAfter: 80 }),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [1800, 1600, 2000, 3626],
    rows: [
      new TableRow({ children: [
        headerCell('参数名称', 1800), headerCell('取值范围', 1600), headerCell('默认值', 2000), headerCell('说明', 3626)
      ]}),
      new TableRow({ children: [
        bodyCell('相似度阈值', 1800, true, true), bodyCell('0.0 ~ 1.0', 1600, true), bodyCell('0.8', 2000, true), bodyCell('判断"响应"的最低语义相似度。值越高，判断标准越严格，更多条目可能被标注为"澄清"', 3626, true)
      ]}),
      new TableRow({ children: [
        bodyCell('忠于原文', 1800, false, true), bodyCell('0.0 ~ 1.0', 1600), bodyCell('0.9', 2000), bodyCell('控制 AI 在生成判断说明时对原文的还原程度。值越高，输出内容越贴近原文表述', 3626)
      ]}),
      new TableRow({ children: [
        bodyCell('输出粒度', 1800, true, true), bodyCell('细/中/粗粒度', 1600, true), bodyCell('细粒度', 2000, true), bodyCell('细粒度：每条需求逐项分析；中粒度：按功能分组；粗粒度：整体总结性分析', 3626, true)
      ]}),
    ]
  }),
  emptyLine(80),
  para('参数调整建议：', { bold: true, spaceAfter: 40 }),
  bulletItem('首次使用或不确定时，保持默认参数（相似度 0.8，忠实度 0.9，细粒度）'),
  bulletItem('需求文档内容较宽泛、表述不严谨时，可适当降低相似度阈值至 0.6~0.7'),
  bulletItem('文档条目很多但只需整体评估时，可选择"粗粒度"以加快分析速度'),
  bulletItem('对输出报告需要精确引用原文时，忠实度建议保持 0.9 以上'),
  emptyLine(60),
  para('参数操作按钮：', { bold: true, spaceAfter: 40 }),
  bulletItem('保存参数：将当前参数设置保存为默认值，下次打开自动加载'),
  bulletItem('重置参数：将参数恢复为系统初始默认值'),
  emptyLine(80),
  h3('3.2.2  启动比对任务'),
  para('确认文档选择和参数配置无误后，点击"开始比对"按钮启动分析任务。', { spaceAfter: 60 }),
  para('任务执行过程中：', { bold: true, spaceAfter: 40 }),
  bulletItem('按钮将显示加载状态，此时请勿重复点击'),
  bulletItem('根据文档长度和服务器负载，通常需要 1~10 分钟'),
  bulletItem('任务完成后，结果表格自动出现在按钮下方'),
  emptyLine(60),
  tip('如比对任务等待时间超过 15 分钟仍无结果，可能是模型服务繁忙，请稍后重试或联系管理员。', 'warn'),
  emptyLine(80),
  h3('3.2.3  查看比对结果'),
  para('比对完成后，页面下方将显示结构化结果表格，包含以下字段：', { spaceAfter: 60 }),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [1800, 2200, 5026],
    rows: [
      new TableRow({ children: [
        headerCell('字段名称', 1800), headerCell('数据来源', 2200), headerCell('说明', 5026)
      ]}),
      new TableRow({ children: [
        bodyCell('序号', 1800, true), bodyCell('系统生成', 2200, true), bodyCell('需求项的顺序编号', 5026, true)
      ]}),
      new TableRow({ children: [
        bodyCell('需求项内容', 1800), bodyCell('新需求文档', 2200), bodyCell('从新需求文档中提取的原文需求内容', 5026)
      ]}),
      new TableRow({ children: [
        bodyCell('判断结果', 1800, true), bodyCell('AI 分析', 2200, true), bodyCell('响应 / 偏离 / 澄清（详见第四章）', 5026, true)
      ]}),
      new TableRow({ children: [
        bodyCell('备注', 1800), bodyCell('AI 分析', 2200), bodyCell('AI 对判断结果的文字说明，偏离和澄清会有详细解释', 5026)
      ]}),
      new TableRow({ children: [
        bodyCell('标准文档对应内容', 1800, true), bodyCell('标准库', 2200, true), bodyCell('与该需求项最相关的标准条目原文', 5026, true)
      ]}),
      new TableRow({ children: [
        bodyCell('新需求文档具体内容', 1800), bodyCell('新需求文档', 2200), bodyCell('新需求文档中该条目的详细原文', 5026)
      ]}),
    ]
  }),
  emptyLine(80),
  para('结果筛选：在"按需求项内容搜索"输入框中输入关键词，可快速过滤显示相关条目。', { size: 22, spaceAfter: 40 }),
  emptyLine(100),
  h2('3.3  结果导出'),
  h3('3.3.1  导出 Excel 结果表'),
  bulletItem('点击"导出 XLSX"按钮，浏览器将自动下载 Excel 文件'),
  bulletItem('文件包含完整的比对结果，格式规范，可直接用于存档和汇报'),
  bulletItem('建议将文件命名规范化，如：比对结果_X1000_V1.0_20260506.xlsx'),
  emptyLine(60),
  h3('3.3.2  导出 JSON 数据'),
  bulletItem('点击"导出 JSON"按钮，下载机器可读的 JSON 格式结果'),
  bulletItem('适用于数据二次处理或系统对接'),
  emptyLine(60),
  h3('3.3.3  下载标注 Word 文档'),
  bulletItem('比对完成后，若有"下载标注文档"按钮（绿色），即可下载'),
  bulletItem('文档在原始需求文档基础上，添加了批注和颜色高亮标注'),
  bulletItem('偏离和澄清条目会被重点标识，响应条目通常不额外标注'),
  bulletItem('打开后在 Word 的"审阅 → 批注"面板查看全部批注'),
  emptyLine(60),
  tip('标注 Word 文档适合直接发给工程师进行人工复核，批注内容包含 AI 的分析说明。', 'note'),
  emptyLine(100),
  h2('3.4  标准文档管理'),
  h3('3.4.1  标准库版本列表'),
  para('页面上方显示当前系统中已有的所有标准库版本，包含以下信息：', { spaceAfter: 60 }),
  bulletItem('机型：适用的设备型号'),
  bulletItem('版本：标准文档的版本号'),
  bulletItem('条目数：该版本包含的标准需求项数量'),
  bulletItem('最近更新：最后一次修改时间'),
  bulletItem('来源文件：原始上传文件名'),
  bulletItem('操作：点击"加载"可将该版本加载为当前编辑状态'),
  emptyLine(80),
  h3('3.4.2  标准条目维护'),
  para('系统支持人工直接编辑标准库内容：', { spaceAfter: 60 }),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [2000, 7026],
    rows: [
      new TableRow({ children: [
        headerCell('操作', 2000), headerCell('说明', 7026)
      ]}),
      new TableRow({ children: [
        bodyCell('加载版本', 2000, true), bodyCell('输入机型和版本号，点击"加载版本"，调取对应标准库内容', 7026, true)
      ]}),
      new TableRow({ children: [
        bodyCell('新增行', 2000), bodyCell('点击"新增行"在列表末尾添加一条空白标准需求项', 7026)
      ]}),
      new TableRow({ children: [
        bodyCell('编辑内容', 2000, true), bodyCell('直接在表格中点击文本框进行修改', 7026, true)
      ]}),
      new TableRow({ children: [
        bodyCell('删除选中', 2000), bodyCell('勾选要删除的行，点击"删除选中"', 7026)
      ]}),
      new TableRow({ children: [
        bodyCell('保存当前版本', 2000, true), bodyCell('点击"保存当前版本"将修改写入系统，保存后立即生效', 7026, true)
      ]}),
      new TableRow({ children: [
        bodyCell('重置', 2000), bodyCell('丢弃当前未保存的修改，恢复到最后一次保存的状态', 7026)
      ]}),
    ]
  }),
  emptyLine(80),
  tip('标准库修改完成后必须点击"保存当前版本"，否则修改内容在刷新页面后会丢失。', 'warn'),
  emptyLine(100),
  h2('3.5  操作历史'),
  para('系统自动记录最近的操作记录，每条记录包含：', { spaceAfter: 60 }),
  bulletItem('操作时间：精确到秒的时间戳'),
  bulletItem('动作类型：上传、比对、导出等操作类型'),
  bulletItem('文档名称：操作涉及的文件名'),
  bulletItem('操作结果：成功或失败状态'),
  emptyLine(60),
  tip('操作历史仅供回溯参考，如需长期保存比对结果请及时导出 Excel 文件。', 'info'),
  emptyLine(100),
  new Paragraph({ children: [new PageBreak()] }),
];

// ===================== 第四章：结果说明 =====================
const chapter4 = () => [
  h1('第四章  比对结果说明'),
  h2('4.1  三种判断类型'),
  para('系统将每条新需求项与标准库进行比对后，输出三种判断结果之一：', { spaceAfter: 80 }),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [1600, 2200, 3000, 2226],
    rows: [
      new TableRow({ children: [
        headerCell('判断类型', 1600), headerCell('含义', 2200), headerCell('处理建议', 3000), headerCell('在报告中的标识', 2226)
      ]}),
      new TableRow({ children: [
        cell('✅ 响应', { width: 1600, bold: true, color: COLOR_SUCCESS, shading: { fill: 'E8F5E9', type: ShadingType.CLEAR } }),
        bodyCell('新需求基本满足标准要求，无明显差异', 2200, false),
        bodyCell('通常不需要额外处理，可直接批准', 3000, false),
        bodyCell('Excel 中标注"响应"，Word 中一般不额外标识', 2226, false),
      ]}),
      new TableRow({ children: [
        cell('❌ 偏离', { width: 1600, bold: true, color: COLOR_DANGER, shading: { fill: 'FEECEC', type: ShadingType.CLEAR } }),
        bodyCell('新需求与标准存在明显不一致，如参数值不同、功能缺失等', 2200, true),
        bodyCell('需由工程师评估风险，决定是否接受偏离或要求客户修改', 3000, true),
        bodyCell('Excel 中标注"偏离"，Word 中用批注和颜色重点标识', 2226, true),
      ]}),
      new TableRow({ children: [
        cell('❓ 澄清', { width: 1600, bold: true, color: COLOR_ORANGE, shading: { fill: 'FFF8E1', type: ShadingType.CLEAR } }),
        bodyCell('新需求信息不足、表述不明确，或无法与标准建立可靠对应关系', 2200, false),
        bodyCell('需向客户发出澄清请求，获取补充信息后再做判断', 3000, false),
        bodyCell('Excel 中标注"澄清"，Word 中标注并附带说明', 2226, false),
      ]}),
    ]
  }),
  emptyLine(100),
  h2('4.2  Excel 结果表使用指南'),
  para('下载的 Excel 文件包含完整的比对结果，建议按以下方式使用：', { spaceAfter: 60 }),
  numItem('打开 Excel 文件，查看整体概况（条目总数、各类型数量比例）'),
  numItem('使用 Excel 筛选功能（Ctrl+Shift+L），将"判断结果"列筛选为"偏离"'),
  numItem('逐条阅读"备注"字段，了解 AI 的分析依据'),
  numItem('对照"标准文档对应内容"和"新需求文档具体内容"，判断偏离程度'),
  numItem('重复以上步骤处理"澄清"条目，确定需要向客户澄清的问题'),
  numItem('在 Excel 中添加工程师意见列，记录处置决定'),
  emptyLine(80),
  h2('4.3  Word 标注文档使用指南'),
  para('标注 Word 文档保留了原始需求文档的完整格式，并在其基础上添加了审核标注：', { spaceAfter: 60 }),
  bulletItem('批注内容：右侧批注面板显示 AI 的判断说明（偏离/澄清的分析文字）'),
  bulletItem('颜色高亮：偏离和澄清的相关文本通常会有颜色背景高亮'),
  bulletItem('汇总页：部分复杂文本框中的内容会在文档末尾汇总列出'),
  emptyLine(60),
  para('查看批注的方法：打开 Word 文档 → 点击顶部菜单"审阅" → 确认"显示批注"处于开启状态。', { size: 21, italic: true, spaceAfter: 40 }),
  emptyLine(60),
  tip('如果打开 Word 文档后看不到批注，请检查 Word 的"审阅"选项卡中"批注"显示是否已开启。', 'note'),
  emptyLine(100),
  new Paragraph({ children: [new PageBreak()] }),
];

// ===================== 第五章：常见问题 =====================
const chapter5 = () => [
  h1('第五章  常见问题与解决方案'),
  h2('5.1  文件上传问题'),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [3600, 5426],
    rows: [
      new TableRow({ children: [
        headerCell('问题现象', 3600), headerCell('解决方案', 5426)
      ]}),
      new TableRow({ children: [
        bodyCell('上传后在列表中找不到文件', 3600, true), bodyCell('刷新页面后重新查看文件列表；如仍未出现，联系管理员检查服务器 uploads 目录', 5426, true)
      ]}),
      new TableRow({ children: [
        bodyCell('上传提示"格式不支持"', 3600), bodyCell('检查文件格式是否符合要求：新需求文档支持 .docx/.pdf/.txt，标准文档支持 .xlsx/.xls/.txt', 5426)
      ]}),
      new TableRow({ children: [
        bodyCell('文件上传后内容解析错误', 3600, true), bodyCell('确认文档未损坏，内容可正常打开；对于 Excel，检查数据是否在第一个工作表的规范列中', 5426, true)
      ]}),
      new TableRow({ children: [
        bodyCell('加密文件解密失败', 3600), bodyCell('确认文件路径正确；联系管理员检查解密服务（http://192.168.100.15:8082）是否正常运行及共享目录权限', 5426)
      ]}),
    ]
  }),
  emptyLine(80),
  h2('5.2  文档比对问题'),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [3600, 5426],
    rows: [
      new TableRow({ children: [
        headerCell('问题现象', 3600), headerCell('解决方案', 5426)
      ]}),
      new TableRow({ children: [
        bodyCell('"开始比对"按钮置灰无法点击', 3600, true), bodyCell('确认已在文档上传页选择了新需求文档（点击"选择用于比对"），且标准库已加载', 5426, true)
      ]}),
      new TableRow({ children: [
        bodyCell('比对等待时间很长（超过10分钟）', 3600), bodyCell('可能是 AI 模型服务繁忙；管理员可查看日志中的 [llm:start] 和 [llm:end] 记录；等待后重试', 5426)
      ]}),
      new TableRow({ children: [
        bodyCell('Excel 结果中"标准文档对应内容"列为空', 3600, true), bodyCell('先确认标准文档已正确同步到对应机型和版本；返回"文档比对"页重新选择标准版本后再次比对', 5426, true)
      ]}),
      new TableRow({ children: [
        bodyCell('比对结果全部为"澄清"，无"响应"', 3600), bodyCell('相似度阈值可能设置过高；尝试将阈值从 0.8 降低至 0.6，重新比对', 5426)
      ]}),
      new TableRow({ children: [
        bodyCell('比对完成但无法下载结果', 3600, true), bodyCell('确认任务已完成（结果表格已显示）；联系管理员检查 outputs 和 exports 目录磁盘空间', 5426, true)
      ]}),
    ]
  }),
  emptyLine(80),
  h2('5.3  结果查看问题'),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [3600, 5426],
    rows: [
      new TableRow({ children: [
        headerCell('问题现象', 3600), headerCell('解决方案', 5426)
      ]}),
      new TableRow({ children: [
        bodyCell('打开标注 Word 文档看不到批注', 3600, true), bodyCell('在 Word 中点击"审阅"→ 确认"显示批注"已开启；部分批注可能在批注面板中，注意展开查看', 5426, true)
      ]}),
      new TableRow({ children: [
        bodyCell('Word 标注文档格式错乱', 3600), bodyCell('尝试用最新版 Microsoft Word 打开（建议 2016 及以上版本）；部分复杂格式可能在 WPS 中显示异常', 5426)
      ]}),
      new TableRow({ children: [
        bodyCell('Excel 文件下载后打开报错', 3600, true), bodyCell('确认本地安装了 Excel 或兼容软件；若文件损坏，重新执行比对后再次导出', 5426, true)
      ]}),
    ]
  }),
  emptyLine(100),
  new Paragraph({ children: [new PageBreak()] }),
];

// ===================== 第六章：参数配置参考 =====================
const chapter6 = () => [
  h1('第六章  参数配置参考'),
  h2('6.1  参数推荐配置'),
  para('以下为针对不同使用场景的参数配置建议：', { spaceAfter: 80 }),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [2000, 1600, 1600, 1600, 2226],
    rows: [
      new TableRow({ children: [
        headerCell('使用场景', 2000), headerCell('相似度阈值', 1600), headerCell('忠于原文', 1600), headerCell('输出粒度', 1600), headerCell('说明', 2226)
      ]}),
      new TableRow({ children: [
        bodyCell('严格合规审核', 2000, true), bodyCell('0.9', 1600, true), bodyCell('0.9', 1600, true), bodyCell('细粒度', 1600, true), bodyCell('适合高风险合同的逐条严格核查', 2226, true)
      ]}),
      new TableRow({ children: [
        bodyCell('常规技术协议', 2000), bodyCell('0.8', 1600), bodyCell('0.9', 1600), bodyCell('细粒度', 1600), bodyCell('日常使用的推荐配置', 2226)
      ]}),
      new TableRow({ children: [
        bodyCell('宽泛需求快速筛查', 2000, true), bodyCell('0.6', 1600, true), bodyCell('0.8', 1600, true), bodyCell('中粒度', 1600, true), bodyCell('需求表述模糊时避免过多"澄清"项', 2226, true)
      ]}),
      new TableRow({ children: [
        bodyCell('大型文档概览', 2000), bodyCell('0.7', 1600), bodyCell('0.8', 1600), bodyCell('粗粒度', 1600), bodyCell('快速了解整体符合情况，节省时间', 2226)
      ]}),
    ]
  }),
  emptyLine(80),
  h2('6.2  支持文件格式汇总'),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [2400, 2000, 4626],
    rows: [
      new TableRow({ children: [
        headerCell('文档类型', 2400), headerCell('支持格式', 2000), headerCell('备注', 4626)
      ]}),
      new TableRow({ children: [
        bodyCell('新需求文档', 2400, true), bodyCell('.docx / .pdf / .txt', 2000, true), bodyCell('推荐使用 .docx，结构化内容解析效果最佳', 4626, true)
      ]}),
      new TableRow({ children: [
        bodyCell('标准文档', 2400), bodyCell('.xlsx / .xls / .txt', 2000), bodyCell('推荐使用 .xlsx，系统按行自动解析每条标准需求', 4626)
      ]}),
      new TableRow({ children: [
        bodyCell('导出结果', 2400, true), bodyCell('.xlsx / .json / .docx', 2000, true), bodyCell('Excel 表格、JSON 数据、带批注 Word 文档', 4626, true)
      ]}),
    ]
  }),
  emptyLine(100),
  h2('6.3  使用规范建议'),
  bulletItem('文档命名规范：建议包含机型、版本和日期，如"X1000_V2.0_需求文档_20260506.docx"'),
  bulletItem('标准库管理：每次标准文档更新后，必须重新上传并同步，再重新比对'),
  bulletItem('结果归档：每次比对完成后及时下载并保存 Excel 结果表，系统不长期保留历史结果'),
  bulletItem('人工复核：AI 分析结果仅供辅助参考，所有最终判断必须由工程师人工确认'),
  bulletItem('大文档建议：对 50 页以上的大型 Word 文档，建议等待页面完全加载后再操作，避免重复点击'),
  bulletItem('浏览器建议：使用 Chrome 或 Edge 最新版，避免使用 IE 或过旧的浏览器版本'),
  emptyLine(100),
  new Paragraph({ children: [new PageBreak()] }),
];

// ===================== 附录 =====================
const appendix = () => [
  h1('附  录'),
  h2('附录 A  版本记录'),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [1400, 2000, 2000, 3626],
    rows: [
      new TableRow({ children: [
        headerCell('版本号', 1400), headerCell('发布日期', 2000), headerCell('修改人', 2000), headerCell('主要变更内容', 3626)
      ]}),
      new TableRow({ children: [
        bodyCell('V1.0', 1400, true), bodyCell('2026-05-06', 2000, true), bodyCell('系统管理员', 2000, true), bodyCell('首次发布，包含文档上传、比对、标准库管理等核心功能说明', 3626, true)
      ]}),
    ]
  }),
  emptyLine(80),
  h2('附录 B  联系与支持'),
  para('如在使用过程中遇到技术问题，请通过以下方式联系：', { spaceAfter: 60 }),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [2400, 6626],
    rows: [
      new TableRow({ children: [
        headerCell('支持类型', 2400), headerCell('联系方式', 6626)
      ]}),
      new TableRow({ children: [
        bodyCell('系统访问异常', 2400, true), bodyCell('联系系统管理员，检查服务器 http://192.168.100.16:15054/ 运行状态', 6626, true)
      ]}),
      new TableRow({ children: [
        bodyCell('文件解密失败', 2400), bodyCell('联系管理员检查解密服务 http://192.168.100.15:8082 和目录权限', 6626)
      ]}),
      new TableRow({ children: [
        bodyCell('AI 模型异常', 2400, true), bodyCell('联系管理员查看模型服务日志（[llm:start]/[llm:end] 标记）', 6626, true)
      ]}),
      new TableRow({ children: [
        bodyCell('功能使用咨询', 2400), bodyCell('参考本手册各章节说明，或联系系统负责人', 6626)
      ]}),
    ]
  }),
  emptyLine(80),
  h2('附录 C  术语说明'),
  new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [2400, 6626],
    rows: [
      new TableRow({ children: [
        headerCell('术语', 2400), headerCell('解释', 6626)
      ]}),
      new TableRow({ children: [
        bodyCell('响应', 2400, true), bodyCell('新需求与标准要求基本一致，无明显偏差', 6626, true)
      ]}),
      new TableRow({ children: [
        bodyCell('偏离', 2400), bodyCell('新需求与标准要求存在明显差异，如参数不符、功能缺失等', 6626)
      ]}),
      new TableRow({ children: [
        bodyCell('澄清', 2400, true), bodyCell('新需求表述不清楚或信息不足，需要进一步澄清确认', 6626, true)
      ]}),
      new TableRow({ children: [
        bodyCell('相似度阈值', 2400), bodyCell('判断两段文本语义是否"基本一致"的量化标准，取值 0~1，越高越严格', 6626)
      ]}),
      new TableRow({ children: [
        bodyCell('标准库', 2400, true), bodyCell('企业内部按机型和版本维护的标准技术需求条目集合', 6626, true)
      ]}),
      new TableRow({ children: [
        bodyCell('输出粒度', 2400), bodyCell('AI 分析的详细程度：细粒度逐条分析，粗粒度整体概括', 6626)
      ]}),
      new TableRow({ children: [
        bodyCell('加密解密', 2400, true), bodyCell('公司专有的文件加密保护机制，系统通过内部接口自动完成解密', 6626, true)
      ]}),
    ]
  }),
  emptyLine(100),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 200, after: 100 },
    border: { top: { style: BorderStyle.SINGLE, size: 4, color: 'CCCCCC', space: 8 } },
    children: [new TextRun({ text: '— 文档结束 —', size: 20, font: 'Microsoft YaHei', color: COLOR_MUTED, italics: true })]
  })
];

// ===================== 组装文档 =====================
const allChildren = [
  ...coverSection(),
  ...tocSection(),
  ...chapter1(),
  ...chapter2(),
  ...chapter3(),
  ...chapter4(),
  ...chapter5(),
  ...chapter6(),
  ...appendix(),
];

const doc = new Document({
  styles: {
    default: {
      document: { run: { font: 'Microsoft YaHei', size: 22, color: COLOR_TEXT } },
    },
    paragraphStyles: [
      {
        id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { size: 36, bold: true, font: 'Microsoft YaHei', color: COLOR_PRIMARY },
        paragraph: { spacing: { before: 300, after: 200 }, outlineLevel: 0 }
      },
      {
        id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { size: 28, bold: true, font: 'Microsoft YaHei', color: COLOR_SECONDARY },
        paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 1 }
      },
      {
        id: 'Heading3', name: 'Heading 3', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { size: 24, bold: true, font: 'Microsoft YaHei', color: '333333' },
        paragraph: { spacing: { before: 180, after: 80 }, outlineLevel: 2 }
      },
    ]
  },
  numbering: {
    config: [
      {
        reference: 'bullets',
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }, {
          level: 1, format: LevelFormat.BULLET, text: '◦', alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 1080, hanging: 360 } } }
        }]
      },
      {
        reference: 'numbers',
        levels: [{
          level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }]
      },
      {
        reference: 'numbers2',
        levels: [{
          level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }]
      },
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: PAGE_WIDTH_DXA, height: PAGE_HEIGHT_DXA },
        margin: { top: MARGIN, right: MARGIN, bottom: MARGIN, left: MARGIN }
      }
    },
    headers: {
      default: new Header({
        children: [new Paragraph({
          alignment: AlignmentType.RIGHT,
          border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: 'CCCCCC', space: 4 } },
          spacing: { before: 0, after: 100 },
          children: [new TextRun({ text: '智能文档比对系统（非标装备版）用户手册', size: 18, font: 'Microsoft YaHei', color: COLOR_MUTED })]
        })]
      })
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          alignment: AlignmentType.CENTER,
          border: { top: { style: BorderStyle.SINGLE, size: 4, color: 'CCCCCC', space: 4 } },
          spacing: { before: 100, after: 0 },
          children: [
            new TextRun({ text: '第 ', size: 18, font: 'Microsoft YaHei', color: COLOR_MUTED }),
            new TextRun({ children: [PageNumber.CURRENT], size: 18, font: 'Microsoft YaHei', color: COLOR_MUTED }),
            new TextRun({ text: ' 页', size: 18, font: 'Microsoft YaHei', color: COLOR_MUTED }),
          ]
        })]
      })
    },
    children: allChildren,
  }]
});

const outputPath = path.join(__dirname, '智能文档比对系统用户手册.docx');
Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync(outputPath, buffer);
  console.log('✅ 用户手册已生成：' + outputPath);
}).catch(err => {
  console.error('❌ 生成失败：', err);
  process.exit(1);
});
