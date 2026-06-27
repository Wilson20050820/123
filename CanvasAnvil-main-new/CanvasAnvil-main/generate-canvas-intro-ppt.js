
import PptxGenJS from 'pptxgenjs';
import { fileURLToPath } from 'url';
import path from 'path';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ppt = new PptxGenJS();

// 基础配置
const colors = {
  dark: '#333333',
  light: '#FFFFFF',
  primary: '#2563EB',
  secondary: '#16A34A',
  accent: '#F59E0B',
  gray: '#666666',
  bgLight: '#F8FAFC',
};

const fonts = {
  title: { name: 'Microsoft YaHei', size: 32, bold: true },
  subtitle: { name: 'Microsoft YaHei', size: 22 },
  body: { name: 'Microsoft YaHei', size: 18 },
  bullet: { name: 'Microsoft YaHei', size: 16 },
  code: { name: 'Consolas', size: 13 },
};

// 封面页
function addCover() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.primary };
  slide.addText('CanvasAnvil', { ...fonts.title, x: 3, y: 2.5, color: colors.light });
  slide.addText('新增画布功能讲解', { ...fonts.subtitle, x: 3, y: 4, color: colors.accent });
  slide.addText('演讲人：[你的名字]', { ...fonts.body, x: 3, y: 5.5, color: colors.light });
}

// 开场白
function addOpening() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };
  slide.addText('开场白', { ...fonts.title, x: 2, y: 1, color: colors.dark });
  slide.addText('• CanvasAnvil 是基于 React + TypeScript 的 AI 绘图工具', { ...fonts.bullet, x: 2, y: 2.5, color: colors.dark });
  slide.addText('• 原版本只有三个画布功能', { ...fonts.bullet, x: 2, y: 3.2, color: colors.dark });
  slide.addText('• 本次分享：新增三个画布 + 界面优化', { ...fonts.bullet, x: 2, y: 3.9, color: colors.dark });
}

// 目录页
function addTOC() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };
  slide.addText('目录', { ...fonts.title, x: 2, y: 1, color: colors.dark });
  
  const items = ['项目概述', '代码结构说明', '海报设计画布', '信息图画布', '产品介绍画布', '界面优化', '学习总结'];
  items.forEach((item, i) => {
    slide.addText(`${i + 1}. ${item}`, { ...fonts.body, x: 2, y: 2.2 + i * 0.6, color: colors.dark });
  });
}

// 项目概述
function addOverview() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };
  
  slide.addText('项目概述', { ...fonts.title, x: 2, y: 0.8, color: colors.dark });
  
  slide.addText('旧版本画布', { ...fonts.subtitle, x: 2, y: 2.2, color: colors.gray });
  slide.addText('1. 流程图画布 (flow)', { ...fonts.bullet, x: 2, y: 2.9, color: colors.dark });
  slide.addText('2. 室内设计画布 (cad)', { ...fonts.bullet, x: 2, y: 3.5, color: colors.dark });
  slide.addText('3. PPT画布 (ppt)', { ...fonts.bullet, x: 2, y: 4.1, color: colors.dark });
  
  slide.addText('新增画布', { ...fonts.subtitle, x: 6, y: 2.2, color: colors.accent });
  slide.addText('1. 海报设计画布 (poster)', { ...fonts.bullet, x: 6, y: 2.9, color: colors.dark });
  slide.addText('2. 信息图画布 (infographic)', { ...fonts.bullet, x: 6, y: 3.5, color: colors.dark });
  slide.addText('3. 产品介绍画布 (product)', { ...fonts.bullet, x: 6, y: 4.1, color: colors.dark });
}

// 代码结构说明
function addCodeStructure() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };
  
  slide.addText('代码结构说明', { ...fonts.title, x: 2, y: 0.8, color: colors.dark });
  
  slide.addText('配置文件位置', { ...fonts.subtitle, x: 2, y: 2, color: colors.primary });
  slide.addText('1. data.ts - 基础配置', { ...fonts.bullet, x: 2, y: 2.7, color: colors.dark });
  slide.addText('   (第14-75行 portalCanvasItems数组)', { ...fonts.code, x: 2.5, y: 3.3, color: colors.gray });
  slide.addText('2. PortalPage.tsx - 详细配置', { ...fonts.bullet, x: 2, y: 3.9, color: colors.dark });
  slide.addText('   (第102-220行 detailConfigs对象)', { ...fonts.code, x: 2.5, y: 4.5, color: colors.gray });
}

// 配置结构示例
function addConfigExample() {
  const slide = ppt.addSlide();
  slide.background = { color: '#1E293B' };
  
  slide.addText('配置结构示例', { ...fonts.title, x: 2, y: 0.8, color: colors.light });
  
  const codeLines = [
    '{',
    '  id: "infographic",',
    '  zhTitle: "信息图画布",',
    '  enTitle: "Infographic Canvas",',
    '  zhSummary: "数据表达、版式编排",',
    '  image: "/examples/infographic/01.png",',
    '  accent: "#10A37F",',
    '}',
  ];
  
  codeLines.forEach((line, i) => {
    slide.addText(line, { ...fonts.code, x: 2, y: 2 + i * 0.5, color: '#94A3B8' });
  });
  
  slide.addText('字段说明', { ...fonts.subtitle, x: 7, y: 2, color: colors.accent });
  slide.addText('• id: 唯一标识', { ...fonts.bullet, x: 7, y: 2.7, color: colors.light });
  slide.addText('• zhTitle: 中文名称', { ...fonts.bullet, x: 7, y: 3.3, color: colors.light });
  slide.addText('• accent: 主题色', { ...fonts.bullet, x: 7, y: 3.9, color: colors.light });
  slide.addText('• image: 预览图路径', { ...fonts.bullet, x: 7, y: 4.5, color: colors.light });
}

// 海报设计画布功能
function addPoster() {
  const slide = ppt.addSlide();
  slide.background = { color: '#FEF3C7' };
  
  slide.addText('海报设计画布', { ...fonts.title, x: 2, y: 0.8, color: colors.dark });
  slide.addText('代码位置：data.ts 第45-54行', { ...fonts.bullet, x: 2, y: 1.8, color: colors.gray });
  
  slide.addText('功能特点', { ...fonts.subtitle, x: 2, y: 2.8, color: colors.accent });
  slide.addText('• 多尺寸支持（横版/竖版）', { ...fonts.bullet, x: 2, y: 3.5, color: colors.dark });
  slide.addText('• 多风格快速切换', { ...fonts.bullet, x: 2, y: 4.1, color: colors.dark });
  slide.addText('• 文案自动排版', { ...fonts.bullet, x: 2, y: 4.7, color: colors.dark });
  slide.addText('• 支持局部微调', { ...fonts.bullet, x: 2, y: 5.3, color: colors.dark });
}

// 海报画布代码
function addPosterCode() {
  const slide = ppt.addSlide();
  slide.background = { color: '#1E293B' };
  
  slide.addText('海报画布代码', { ...fonts.title, x: 2, y: 0.8, color: colors.light });
  
  const codeLines = [
    '{',
    '  id: "poster",',
    '  zhTitle: "海报画布",',
    '  enTitle: "Poster Canvas",',
    '  zhSummary: "快速生成风格统一的宣传海报",',
    '  image: "/examples/poster/01.png",',
    '  angle: 90,',
    '  accent: "#FF6B2C",',
    '}',
  ];
  
  codeLines.forEach((line, i) => {
    slide.addText(line, { ...fonts.code, x: 2, y: 2 + i * 0.5, color: '#94A3B8' });
  });
  
  slide.addText('详细配置位置', { ...fonts.subtitle, x: 7, y: 2, color: colors.accent });
  slide.addText('PortalPage.tsx 第151-173行', { ...fonts.bullet, x: 7, y: 2.7, color: colors.light });
}

// 海报画布步骤
function addPosterSteps() {
  const slide = ppt.addSlide();
  slide.background = { color: '#FEF3C7' };
  
  slide.addText('海报画布实现步骤', { ...fonts.title, x: 2, y: 0.8, color: colors.dark });
  
  const steps = [
    '1. 输入主题',
    '2. 设定风格',
    '3. 生成主视觉',
    '4. 编排文字',
    '5. 局部微调',
    '6. 导出海报',
  ];
  
  steps.forEach((step, i) => {
    slide.addText(step, { ...fonts.body, x: 2 + (i % 2) * 5, y: 2 + Math.floor(i / 2) * 1, color: colors.dark });
  });
}

// 信息图画布功能
function addInfographic() {
  const slide = ppt.addSlide();
  slide.background = { color: '#D1FAE5' };
  
  slide.addText('信息图画布', { ...fonts.title, x: 2, y: 0.8, color: colors.dark });
  slide.addText('代码位置：data.ts 第55-64行', { ...fonts.bullet, x: 2, y: 1.8, color: colors.gray });
  
  slide.addText('功能特点', { ...fonts.subtitle, x: 2, y: 2.8, color: colors.secondary });
  slide.addText('• 信息结构化处理', { ...fonts.bullet, x: 2, y: 3.5, color: colors.dark });
  slide.addText('• 智能图表推荐', { ...fonts.bullet, x: 2, y: 4.1, color: colors.dark });
  slide.addText('• 一页式信息呈现', { ...fonts.bullet, x: 2, y: 4.7, color: colors.dark });
  slide.addText('• 统一视觉风格', { ...fonts.bullet, x: 2, y: 5.3, color: colors.dark });
}

// 信息图画布代码
function addInfographicCode() {
  const slide = ppt.addSlide();
  slide.background = { color: '#1E293B' };
  
  slide.addText('信息图画布代码', { ...fonts.title, x: 2, y: 0.8, color: colors.light });
  
  const codeLines = [
    '{',
    '  id: "infographic",',
    '  zhTitle: "信息图画布",',
    '  enTitle: "Infographic Canvas",',
    '  zhSummary: "数据表达、版式编排与视觉摘要",',
    '  image: "/examples/infographic/01.png",',
    '  angle: 150,',
    '  accent: "#10A37F",',
    '}',
  ];
  
  codeLines.forEach((line, i) => {
    slide.addText(line, { ...fonts.code, x: 2, y: 2 + i * 0.5, color: '#94A3B8' });
  });
  
  slide.addText('详细配置位置', { ...fonts.subtitle, x: 7, y: 2, color: colors.accent });
  slide.addText('PortalPage.tsx 第174-196行', { ...fonts.bullet, x: 7, y: 2.7, color: colors.light });
}

// 信息图画布核心逻辑
function addInfographicLogic() {
  const slide = ppt.addSlide();
  slide.background = { color: '#1E293B' };
  
  slide.addText('信息图画布核心流程', { ...fonts.title, x: 2, y: 0.8, color: colors.light });
  
  const codeLines = [
    'steps: [',
    '  { title: "输入主题/数据", text: "输入主题、要点或数据来源" },',
    '  { title: "信息拆解", text: "拆解关键信息与关系结构" },',
    '  { title: "选择图表", text: "推荐合适的图表与可视化模块" },',
    '  { title: "信息排版", text: "组合模块并生成版式" },',
    '  { title: "视觉润色", text: "统一配色、字体和图标" },',
    '  { title: "导出信息图", text: "导出PNG、PDF、SVG等格式" },',
    ']',
  ];
  
  codeLines.forEach((line, i) => {
    slide.addText(line, { ...fonts.code, x: 2, y: 2 + i * 0.45, color: '#94A3B8' });
  });
}

// 产品介绍画布功能
function addProduct() {
  const slide = ppt.addSlide();
  slide.background = { color: '#DBEAFE' };
  
  slide.addText('产品介绍画布', { ...fonts.title, x: 2, y: 0.8, color: colors.dark });
  slide.addText('代码位置：data.ts 第65-74行', { ...fonts.bullet, x: 2, y: 1.8, color: colors.gray });
  
  slide.addText('功能特点', { ...fonts.subtitle, x: 2, y: 2.8, color: colors.primary });
  slide.addText('• 卖点自动提炼分析', { ...fonts.bullet, x: 2, y: 3.5, color: colors.dark });
  slide.addText('• 高质量主视觉生成', { ...fonts.bullet, x: 2, y: 4.1, color: colors.dark });
  slide.addText('• 参数模块智能编排', { ...fonts.bullet, x: 2, y: 4.7, color: colors.dark });
  slide.addText('• 多用途输出格式', { ...fonts.bullet, x: 2, y: 5.3, color: colors.dark });
}

// 产品画布代码
function addProductCode() {
  const slide = ppt.addSlide();
  slide.background = { color: '#1E293B' };
  
  slide.addText('产品画布代码', { ...fonts.title, x: 2, y: 0.8, color: colors.light });
  
  const codeLines = [
    '{',
    '  id: "product",',
    '  zhTitle: "产品介绍画布",',
    '  enTitle: "Product Canvas",',
    '  zhSummary: "卖点提炼、页面物料与展示册联动",',
    '  image: "/examples/product/01.png",',
    '  angle: 210,',
    '  accent: "#2A89FF",',
    '}',
  ];
  
  codeLines.forEach((line, i) => {
    slide.addText(line, { ...fonts.code, x: 2, y: 2 + i * 0.5, color: '#94A3B8' });
  });
  
  slide.addText('详细配置位置', { ...fonts.subtitle, x: 7, y: 2, color: colors.accent });
  slide.addText('PortalPage.tsx 第197-219行', { ...fonts.bullet, x: 7, y: 2.7, color: colors.light });
}

// 界面优化
function addUIChanges() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };
  
  slide.addText('界面优化修改', { ...fonts.title, x: 2, y: 0.8, color: colors.dark });
  
  const changes = [
    '1. 删除语言切换按钮',
    '2. 删除GitHub跳转按钮',
    '3. 删除页脚信息（GitHub、协议、联系方式）',
    '4. 删除特殊鼠标指针',
    '5. 圆圈轨道动画 → 轮播图',
  ];
  
  changes.forEach((change, i) => {
    slide.addText(change, { ...fonts.bullet, x: 2, y: 2.2 + i * 0.6, color: colors.dark });
  });
}

// 修改位置说明
function addModifyLocation() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };
  
  slide.addText('修改位置说明', { ...fonts.title, x: 2, y: 0.8, color: colors.dark });
  
  slide.addText('修改文件：PortalPage.tsx', { ...fonts.subtitle, x: 2, y: 2, color: colors.primary });
  slide.addText('• Header组件（第337-413行）', { ...fonts.bullet, x: 2, y: 2.7, color: colors.dark });
  slide.addText('  - 删除语言切换和GitHub按钮', { ...fonts.code, x: 2.5, y: 3.3, color: colors.gray });
  slide.addText('• Footer组件（原第500-530行）', { ...fonts.bullet, x: 2, y: 3.9, color: colors.dark });
  slide.addText('  - 已完全删除', { ...fonts.code, x: 2.5, y: 4.5, color: colors.gray });
  slide.addText('• 自定义光标（原第45行）', { ...fonts.bullet, x: 2, y: 5.1, color: colors.dark });
  slide.addText('  - brushCursor变量已删除', { ...fonts.code, x: 2.5, y: 5.7, color: colors.gray });
}

// 学习总结
function addSummary() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };
  
  slide.addText('学习总结', { ...fonts.title, x: 2, y: 0.8, color: colors.dark });
  
  slide.addText('技术收获', { ...fonts.subtitle, x: 2, y: 2, color: colors.primary });
  slide.addText('• React组件开发', { ...fonts.bullet, x: 2, y: 2.7, color: colors.dark });
  slide.addText('• TypeScript类型定义', { ...fonts.bullet, x: 2, y: 3.3, color: colors.dark });
  slide.addText('• 配置驱动设计模式', { ...fonts.bullet, x: 2, y: 3.9, color: colors.dark });
  
  slide.addText('遇到的问题', { ...fonts.subtitle, x: 6, y: 2, color: colors.accent });
  slide.addText('• 配置文件结构理解', { ...fonts.bullet, x: 6, y: 2.7, color: colors.dark });
  slide.addText('• 样式调整与动画调试', { ...fonts.bullet, x: 6, y: 3.3, color: colors.dark });
  slide.addText('• TypeScript类型错误', { ...fonts.bullet, x: 6, y: 3.9, color: colors.dark });
}

// 演示环节
function addDemo() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };
  slide.addText('演示环节', { ...fonts.title, x: 2, y: 0.8, color: colors.dark });
  slide.addText('接下来，演示三个画布的使用方式...', { ...fonts.body, x: 2, y: 2.5, color: colors.dark });
}

// 致谢页
function addThankYou() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.primary };
  slide.addText('谢谢观看！', { ...fonts.title, x: 3, y: 3.5, color: colors.light });
  slide.addText('欢迎交流与提问', { ...fonts.subtitle, x: 3, y: 5, color: colors.accent });
}

// 生成PPT
addCover();
addOpening();
addTOC();
addOverview();
addCodeStructure();
addConfigExample();
addPoster();
addPosterCode();
addPosterSteps();
addInfographic();
addInfographicCode();
addInfographicLogic();
addProduct();
addProductCode();
addUIChanges();
addModifyLocation();
addSummary();
addDemo();
addThankYou();

ppt.writeFile({ fileName: path.join(__dirname, 'canvas-intro-presentation.pptx') })
  .then(() => console.log('PPT生成成功！'))
  .catch(err => console.error('生成失败:', err));
