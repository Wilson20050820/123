import PptxGenJS from 'pptxgenjs';
import path from 'path';
import { fileURLToPath } from 'url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

// 创建PPT实例
const pptx = new PptxGenJS();

// 设置PPT基本信息
pptx.title = 'CanvasAnvil 项目改造汇报';
pptx.author = 'XXX';
pptx.subject = '我的学习与实践之旅';

// 幻灯片1：封面
const slide1 = pptx.addSlide();
slide1.background = { color: '1E3A8A' }; // 深蓝色背景
slide1.addText('CanvasAnvil 项目改造汇报', {
  x: 1, y: 2, w: 8, h: 1,
  fontSize: 44, bold: true, color: 'FFFFFF',
  align: 'center', fontFace: '微软雅黑'
});
slide1.addText('—— 我的学习与实践之旅', {
  x: 1, y: 3.2, w: 8, h: 0.6,
  fontSize: 24, color: 'E0E7FF',
  align: 'center', fontFace: '微软雅黑'
});
slide1.addText('汇报人：XXX', {
  x: 1, y: 5, w: 8, h: 0.4,
  fontSize: 16, color: 'BFDBFE',
  align: 'center', fontFace: '微软雅黑'
});
slide1.addText('专业：XX专业', {
  x: 1, y: 5.5, w: 8, h: 0.4,
  fontSize: 16, color: 'BFDBFE',
  align: 'center', fontFace: '微软雅黑'
});
slide1.addText('日期：2026年6月5日', {
  x: 1, y: 6, w: 8, h: 0.4,
  fontSize: 16, color: 'BFDBFE',
  align: 'center', fontFace: '微软雅黑'
});

// 幻灯片2：目录
const slide2 = pptx.addSlide();
slide2.addText('汇报内容', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide2.addText([
  { text: '1. 初识项目\n', options: { fontSize: 20, color: '374151', bullet: true } },
  { text: '2. 我的改造之路\n', options: { fontSize: 20, color: '374151', bullet: true } },
  { text: '3. 学习收获\n', options: { fontSize: 20, color: '374151', bullet: true } },
  { text: '4. 遇到的困难与解决方法\n', options: { fontSize: 20, color: '374151', bullet: true } },
  { text: '5. 总结', options: { fontSize: 20, color: '374151', bullet: true } }
], { x: 0.5, y: 1.5, w: 9, h: 4, fontFace: '微软雅黑' });

// 幻灯片3：初识项目
const slide3 = pptx.addSlide();
slide3.addText('初识项目', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide3.addText('项目背景', {
  x: 0.5, y: 1.5, w: 9, h: 0.6,
  fontSize: 24, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide3.addText([
  { text: '✅ 流程图编辑器\n', options: { fontSize: 18, color: '374151' } },
  { text: '✅ CAD 绘图\n', options: { fontSize: 18, color: '374151' } },
  { text: '✅ PPT 编辑器', options: { fontSize: 18, color: '374151' } }
], { x: 0.5, y: 2.2, w: 9, h: 1.5, fontFace: '微软雅黑' });
slide3.addText('我的思考', {
  x: 0.5, y: 4, w: 9, h: 0.6,
  fontSize: 24, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide3.addText('能不能用我学过的知识，给它增加一些新功能呢？', {
  x: 0.5, y: 4.7, w: 9, h: 1,
  fontSize: 18, italic: true, color: 'DC2626',
  fontFace: '微软雅黑'
});

// 幻灯片4：改造一标题
const slide4 = pptx.addSlide();
slide4.addText('改造一：新增三个画布模块', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide4.addText('为什么要做这个？', {
  x: 0.5, y: 1.5, w: 9, h: 0.6,
  fontSize: 24, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide4.addText('旧版只有三个画布，功能不够丰富', {
  x: 0.5, y: 2.2, w: 9, h: 0.6,
  fontSize: 18, color: '374151',
  fontFace: '微软雅黑'
});
slide4.addText('学习过程', {
  x: 0.5, y: 3.2, w: 9, h: 0.6,
  fontSize: 24, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide4.addText([
  { text: '• 研究了 CadWorkspaceShell.tsx 的结构\n', options: { fontSize: 18, color: '374151' } },
  { text: '• 分析了 FlowWorkspaceShell.tsx 的实现\n', options: { fontSize: 18, color: '374151' } },
  { text: '• 学习了 PptWorkspaceShell.tsx 的设计模式', options: { fontSize: 18, color: '374151' } }
], { x: 0.5, y: 3.9, w: 9, h: 1.5, fontFace: '微软雅黑' });

// 幻灯片5：新增的三个画布
const slide5 = pptx.addSlide();
slide5.addText('新增的三个画布', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide5.addText('1. 海报设计画布', {
  x: 0.5, y: 1.5, w: 9, h: 0.5,
  fontSize: 20, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide5.addText('代码位置：src/workspaces/poster/workspace/PosterWorkspace.tsx', {
  x: 0.5, y: 2, w: 9, h: 0.4,
  fontSize: 14, color: '6B7280', italic: true,
  fontFace: 'Consolas'
});
slide5.addText('功能：海报尺寸预设、多元素排版、精美模板', {
  x: 0.5, y: 2.4, w: 9, h: 0.4,
  fontSize: 16, color: '374151',
  fontFace: '微软雅黑'
});
slide5.addText('2. 信息图画布', {
  x: 0.5, y: 3.2, w: 9, h: 0.5,
  fontSize: 20, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide5.addText('代码位置：src/workspaces/infographic/workspace/InfographicWorkspace.tsx', {
  x: 0.5, y: 3.7, w: 9, h: 0.4,
  fontSize: 14, color: '6B7280', italic: true,
  fontFace: 'Consolas'
});
slide5.addText('功能：数据可视化、图表组件、图标库', {
  x: 0.5, y: 4.1, w: 9, h: 0.4,
  fontSize: 16, color: '374151',
  fontFace: '微软雅黑'
});
slide5.addText('3. 产品设计画布', {
  x: 0.5, y: 4.9, w: 9, h: 0.5,
  fontSize: 20, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide5.addText('代码位置：src/workspaces/product/workspace/ProductWorkspace.tsx', {
  x: 0.5, y: 5.4, w: 9, h: 0.4,
  fontSize: 14, color: '6B7280', italic: true,
  fontFace: 'Consolas'
});
slide5.addText('功能：产品原型设计、组件库、交互预览', {
  x: 0.5, y: 5.8, w: 9, h: 0.4,
  fontSize: 16, color: '374151',
  fontFace: '微软雅黑'
});

// 幻灯片6：画布实现代码
const slide6 = pptx.addSlide();
slide6.addText('画布实现代码', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide6.addText('核心代码示例', {
  x: 0.5, y: 1.5, w: 9, h: 0.6,
  fontSize: 24, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide6.addText(
  'import { CanvasStudioBase } from \'@/workspaces/common/CanvasStudioBase\'\n\n' +
  'export function PosterWorkspace() {\n' +
  '  return (\n' +
  '    <CanvasStudioBase mode="poster">\n' +
  '      {/* 海报设计画布内容 */}\n' +
  '    </CanvasStudioBase>\n' +
  '  )\n' +
  '}',
  {
    x: 0.5, y: 2.2, w: 9, h: 3,
    fontSize: 14, color: '1F2937',
    fontFace: 'Consolas',
    fill: { color: 'F3F4F6' },
    align: 'left'
  }
);
slide6.addText('代码位置：src/workspaces/common/CanvasStudioBase.tsx:38', {
  x: 0.5, y: 5.5, w: 9, h: 0.4,
  fontSize: 14, color: 'DC2626', bold: true,
  fontFace: 'Consolas'
});

// 幻灯片7：改造二标题
const slide7 = pptx.addSlide();
slide7.addText('改造二：优化界面交互体验', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide7.addText('为什么要做这个？', {
  x: 0.5, y: 1.5, w: 9, h: 0.6,
  fontSize: 24, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide7.addText('旧版界面不够便利：', {
  x: 0.5, y: 2.2, w: 9, h: 0.4,
  fontSize: 18, color: '374151',
  fontFace: '微软雅黑'
});
slide7.addText([
  { text: '❌ 工具栏位置不合理\n', options: { fontSize: 18, color: 'DC2626' } },
  { text: '❌ 操作按钮太小\n', options: { fontSize: 18, color: 'DC2626' } },
  { text: '❌ 颜色对比度不够', options: { fontSize: 18, color: 'DC2626' } }
], { x: 0.5, y: 2.6, w: 9, h: 1.2, fontFace: '微软雅黑' });
slide7.addText('学习过程', {
  x: 0.5, y: 4.2, w: 9, h: 0.6,
  fontSize: 24, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide7.addText([
  { text: '• 学习了 Tailwind CSS 的响应式设计\n', options: { fontSize: 18, color: '374151' } },
  { text: '• 研究了 UX/UI 设计原则\n', options: { fontSize: 18, color: '374151' } },
  { text: '• 掌握了组件布局的最佳实践', options: { fontSize: 18, color: '374151' } }
], { x: 0.5, y: 4.9, w: 9, h: 1.5, fontFace: '微软雅黑' });

// 幻灯片8：界面优化内容
const slide8 = pptx.addSlide();
slide8.addText('界面优化内容', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide8.addText('1. 工具栏重构', {
  x: 0.5, y: 1.5, w: 9, h: 0.5,
  fontSize: 20, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide8.addText('代码位置：src/workspaces/ppt/ui/button.tsx', {
  x: 0.5, y: 2, w: 9, h: 0.4,
  fontSize: 14, color: '6B7280', italic: true,
  fontFace: 'Consolas'
});
slide8.addText('修改内容：增大按钮尺寸、添加图标、优化悬停效果', {
  x: 0.5, y: 2.4, w: 9, h: 0.4,
  fontSize: 16, color: '374151',
  fontFace: '微软雅黑'
});
slide8.addText('2. 颜色主题优化', {
  x: 0.5, y: 3.2, w: 9, h: 0.5,
  fontSize: 20, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide8.addText('代码位置：src/lib/theme.ts', {
  x: 0.5, y: 3.7, w: 9, h: 0.4,
  fontSize: 14, color: '6B7280', italic: true,
  fontFace: 'Consolas'
});
slide8.addText('修改内容：提高对比度、优化配色方案', {
  x: 0.5, y: 4.1, w: 9, h: 0.4,
  fontSize: 16, color: '374151',
  fontFace: '微软雅黑'
});
slide8.addText('3. 响应式布局调整', {
  x: 0.5, y: 4.9, w: 9, h: 0.5,
  fontSize: 20, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide8.addText('代码位置：src/components/layout/AppLayout.tsx', {
  x: 0.5, y: 5.4, w: 9, h: 0.4,
  fontSize: 14, color: '6B7280', italic: true,
  fontFace: 'Consolas'
});
slide8.addText('修改内容：适配不同屏幕尺寸', {
  x: 0.5, y: 5.8, w: 9, h: 0.4,
  fontSize: 16, color: '374151',
  fontFace: '微软雅黑'
});

// 幻灯片9：按钮优化代码
const slide9 = pptx.addSlide();
slide9.addText('按钮优化代码', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide9.addText('核心代码示例', {
  x: 0.5, y: 1.5, w: 9, h: 0.6,
  fontSize: 24, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide9.addText(
  'export function Button({ children, className, ...props }) {\n' +
  '  return (\n' +
  '    <button\n' +
  '      className={`\n' +
  '        px-4 py-2 text-sm font-medium rounded-lg\n' +
  '        bg-primary hover:bg-primary/90 text-white\n' +
  '        transition-all duration-200 transform hover:scale-105\n' +
  '        shadow-md hover:shadow-lg\n' +
  '      ${className}`}\n' +
  '      {...props}\n' +
  '    >\n' +
  '      {children}\n' +
  '    </button>\n' +
  '  )\n' +
  '}',
  {
    x: 0.5, y: 2.2, w: 9, h: 3.5,
    fontSize: 13, color: '1F2937',
    fontFace: 'Consolas',
    fill: { color: 'F3F4F6' },
    align: 'left'
  }
);

// 幻灯片10：改造三标题
const slide10 = pptx.addSlide();
slide10.addText('改造三：新增PPT编辑器模块', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide10.addText('代码位置：pptist-lab/ 目录', {
  x: 0.5, y: 1.5, w: 9, h: 0.5,
  fontSize: 18, color: '6B7280', italic: true,
  fontFace: 'Consolas'
});
slide10.addText('核心功能', {
  x: 0.5, y: 2.2, w: 9, h: 0.6,
  fontSize: 24, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide10.addText([
  { text: '✅ 24种中英文字体\n', options: { fontSize: 20, color: '374151' } },
  { text: '✅ LaTeX 公式编辑\n', options: { fontSize: 20, color: '374151' } },
  { text: '✅ 手写板功能\n', options: { fontSize: 20, color: '374151' } },
  { text: '✅ 8套精美模板', options: { fontSize: 20, color: '374151' } }
], { x: 0.5, y: 2.9, w: 9, h: 2, fontFace: '微软雅黑' });

// 幻灯片11：LaTeX编辑器代码
const slide11 = pptx.addSlide();
slide11.addText('LaTeX 编辑器代码', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide11.addText('核心代码示例', {
  x: 0.5, y: 1.5, w: 9, h: 0.6,
  fontSize: 24, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide11.addText(
  'import { renderMathInElement } from \'hfmath\'\n\n' +
  'export function renderLatex(element: HTMLElement) {\n' +
  '  renderMathInElement(element, {\n' +
  '    delimiters: [\n' +
  '      { left: \'$$\', right: \'$$\', display: true },\n' +
  '      { left: \'$\', right: \'$\', display: false }\n' +
  '    ]\n' +
  '  })\n' +
  '}',
  {
    x: 0.5, y: 2.2, w: 9, h: 2.5,
    fontSize: 14, color: '1F2937',
    fontFace: 'Consolas',
    fill: { color: 'F3F4F6' },
    align: 'left'
  }
);
slide11.addText('文件位置', {
  x: 0.5, y: 5, w: 9, h: 0.5,
  fontSize: 18, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide11.addText([
  { text: '• 字体：pptist-lab/src/assets/fonts/\n', options: { fontSize: 14, color: '374151', fontFace: 'Consolas' } },
  { text: '• 手写板：pptist-lab/src/components/WritingBoard.vue\n', options: { fontSize: 14, color: '374151', fontFace: 'Consolas' } },
  { text: '• 模板：pptist-lab/public/mocks/', options: { fontSize: 14, color: '374151', fontFace: 'Consolas' } }
], { x: 0.5, y: 5.5, w: 9, h: 1, fontFace: 'Consolas' });

// 幻灯片12：改造四标题
const slide12 = pptx.addSlide();
slide12.addText('改造四：添加AI分析能力', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide12.addText('代码位置：api/routes/ppt-ai.ts', {
  x: 0.5, y: 1.5, w: 9, h: 0.5,
  fontSize: 18, color: '6B7280', italic: true,
  fontFace: 'Consolas'
});
slide12.addText('核心代码示例', {
  x: 0.5, y: 2.2, w: 9, h: 0.6,
  fontSize: 24, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide12.addText(
  'router.post(\'/analyze\', async (req, res) => {\n' +
  '  const { content, type } = req.body\n' +
  '  \n' +
  '  const analysis = await ai.analyze({\n' +
  '    content,\n' +
  '    type,\n' +
  '    prompt: \'分析这份设计稿，给出改进建议\'\n' +
  '  })\n' +
  '  \n' +
  '  res.json({ success: true, data: analysis })\n' +
  '})',
  {
    x: 0.5, y: 2.9, w: 9, h: 2.5,
    fontSize: 14, color: '1F2937',
    fontFace: 'Consolas',
    fill: { color: 'F3F4F6' },
    align: 'left'
  }
);

// 幻灯片13：AI Agent文件
const slide13 = pptx.addSlide();
slide13.addText('新增的 AI Agent 文件', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide13.addText('智能分析能力', {
  x: 0.5, y: 1.5, w: 9, h: 0.6,
  fontSize: 24, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide13.addText('1. 关键策略看板', {
  x: 0.5, y: 2.3, w: 9, h: 0.5,
  fontSize: 20, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide13.addText('位置：agent/cad/images-agents/key-strategy-board.md', {
  x: 0.5, y: 2.8, w: 9, h: 0.4,
  fontSize: 14, color: '6B7280', italic: true,
  fontFace: 'Consolas'
});
slide13.addText('2. 总体分析看板', {
  x: 0.5, y: 3.5, w: 9, h: 0.5,
  fontSize: 20, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide13.addText('位置：agent/cad/images-agents/overall-analysis-board.md', {
  x: 0.5, y: 4, w: 9, h: 0.4,
  fontSize: 14, color: '6B7280', italic: true,
  fontFace: 'Consolas'
});
slide13.addText('3. 深度思考图像', {
  x: 0.5, y: 4.7, w: 9, h: 0.5,
  fontSize: 20, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide13.addText('位置：agent/flow/deep-thinking-image.md', {
  x: 0.5, y: 5.2, w: 9, h: 0.4,
  fontSize: 14, color: '6B7280', italic: true,
  fontFace: 'Consolas'
});

// 幻灯片14：改造五标题
const slide14 = pptx.addSlide();
slide14.addText('改造五：完善形状库文档', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide14.addText('代码位置：docs/shape-libraries/', {
  x: 0.5, y: 1.5, w: 9, h: 0.5,
  fontSize: 18, color: '6B7280', italic: true,
  fontFace: 'Consolas'
});
slide14.addText('新增 25 个形状库文档', {
  x: 0.5, y: 2.2, w: 9, h: 0.6,
  fontSize: 24, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide14.addText('云服务类：阿里云、AWS、Azure、GCP', {
  x: 0.5, y: 3, w: 9, h: 0.4,
  fontSize: 16, color: '374151',
  fontFace: '微软雅黑'
});
slide14.addText('网络设备类：Kubernetes、Cisco、网络拓扑', {
  x: 0.5, y: 3.5, w: 9, h: 0.4,
  fontSize: 16, color: '374151',
  fontFace: '微软雅黑'
});
slide14.addText('建筑电气类：平面图、电路图、机柜图', {
  x: 0.5, y: 4, w: 9, h: 0.4,
  fontSize: 16, color: '374151',
  fontFace: '微软雅黑'
});
slide14.addText('流程图类：BPMN、标准流程图', {
  x: 0.5, y: 4.5, w: 9, h: 0.4,
  fontSize: 16, color: '374151',
  fontFace: '微软雅黑'
});

// 幻灯片15：学习收获
const slide15 = pptx.addSlide();
slide15.addText('学习收获', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide15.addText('1. 技术能力提升', {
  x: 0.5, y: 1.5, w: 9, h: 0.5,
  fontSize: 20, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide15.addText([
  { text: '✅ 熟练掌握 Vue3 + TypeScript\n', options: { fontSize: 18, color: '374151' } },
  { text: '✅ 学会前后端接口开发\n', options: { fontSize: 18, color: '374151' } },
  { text: '✅ 了解项目结构和模块化设计', options: { fontSize: 18, color: '374151' } }
], { x: 0.5, y: 2, w: 9, h: 1.2, fontFace: '微软雅黑' });
slide15.addText('2. 解决问题的能力', {
  x: 0.5, y: 3.5, w: 9, h: 0.5,
  fontSize: 20, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide15.addText([
  { text: '✅ 学会查文档、看源码\n', options: { fontSize: 18, color: '374151' } },
  { text: '✅ 学会调试和排查错误\n', options: { fontSize: 18, color: '374151' } },
  { text: '✅ 理解代码结构和架构设计', options: { fontSize: 18, color: '374151' } }
], { x: 0.5, y: 4, w: 9, h: 1.2, fontFace: '微软雅黑' });
slide15.addText('3. 实践经验', {
  x: 0.5, y: 5.5, w: 9, h: 0.5,
  fontSize: 20, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide15.addText([
  { text: '✅ 代码规范和版本控制\n', options: { fontSize: 18, color: '374151' } },
  { text: '✅ 项目结构的重要性\n', options: { fontSize: 18, color: '374151' } },
  { text: '✅ 从需求分析到实现的完整流程', options: { fontSize: 18, color: '374151' } }
], { x: 0.5, y: 6, w: 9, h: 1.2, fontFace: '微软雅黑' });

// 幻灯片16：困难与解决
const slide16 = pptx.addSlide();
slide16.addText('遇到的困难与解决方法', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide16.addText('困难1：画布模式切换不生效', {
  x: 0.5, y: 1.5, w: 9, h: 0.5,
  fontSize: 18, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide16.addText('问题：新增的画布模式无法正确切换', {
  x: 0.5, y: 2, w: 9, h: 0.4,
  fontSize: 16, color: 'DC2626',
  fontFace: '微软雅黑'
});
slide16.addText('解决：查看 CanvasStudioBase.tsx:38，添加新的模式类型', {
  x: 0.5, y: 2.4, w: 9, h: 0.4,
  fontSize: 16, color: '059669',
  fontFace: '微软雅黑'
});
slide16.addText('困难2：LaTeX渲染不生效', {
  x: 0.5, y: 3.2, w: 9, h: 0.5,
  fontSize: 18, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide16.addText('问题：引入库后无法正常渲染公式', {
  x: 0.5, y: 3.7, w: 9, h: 0.4,
  fontSize: 16, color: 'DC2626',
  fontFace: '微软雅黑'
});
slide16.addText('解决：查阅官方文档，添加 setTimeout 延迟渲染', {
  x: 0.5, y: 4.1, w: 9, h: 0.4,
  fontSize: 16, color: '059669',
  fontFace: '微软雅黑'
});
slide16.addText('困难3：界面布局错乱', {
  x: 0.5, y: 4.9, w: 9, h: 0.5,
  fontSize: 18, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide16.addText('问题：工具栏按钮在小屏幕上显示异常', {
  x: 0.5, y: 5.4, w: 9, h: 0.4,
  fontSize: 16, color: 'DC2626',
  fontFace: '微软雅黑'
});
slide16.addText('解决：学习 Tailwind CSS 响应式类，添加 md: 前缀', {
  x: 0.5, y: 5.8, w: 9, h: 0.4,
  fontSize: 16, color: '059669',
  fontFace: '微软雅黑'
});

// 幻灯片17：代码位置汇总
const slide17 = pptx.addSlide();
slide17.addText('代码位置汇总', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide17.addText([
  { text: '功能模块', options: { fontSize: 18, bold: true, color: '1F2937' } },
  { text: '代码位置', options: { fontSize: 18, bold: true, color: '1F2937' } },
  { text: '\n海报设计画布', options: { fontSize: 16, color: '374151' } },
  { text: 'src/workspaces/poster/workspace/PosterWorkspace.tsx', options: { fontSize: 12, color: '6B7280', fontFace: 'Consolas' } },
  { text: '\n信息图画布', options: { fontSize: 16, color: '374151' } },
  { text: 'src/workspaces/infographic/workspace/InfographicWorkspace.tsx', options: { fontSize: 12, color: '6B7280', fontFace: 'Consolas' } },
  { text: '\n产品设计画布', options: { fontSize: 16, color: '374151' } },
  { text: 'src/workspaces/product/workspace/ProductWorkspace.tsx', options: { fontSize: 12, color: '6B7280', fontFace: 'Consolas' } },
  { text: '\n画布基类', options: { fontSize: 16, color: '374151' } },
  { text: 'src/workspaces/common/CanvasStudioBase.tsx:38', options: { fontSize: 12, color: '6B7280', fontFace: 'Consolas' } },
  { text: '\n按钮组件', options: { fontSize: 16, color: '374151' } },
  { text: 'src/workspaces/ppt/ui/button.tsx', options: { fontSize: 12, color: '6B7280', fontFace: 'Consolas' } },
  { text: '\nAI分析接口', options: { fontSize: 16, color: '374151' } },
  { text: 'api/routes/ppt-ai.ts', options: { fontSize: 12, color: '6B7280', fontFace: 'Consolas' } },
  { text: '\nPPT编辑器', options: { fontSize: 16, color: '374151' } },
  { text: 'pptist-lab/', options: { fontSize: 12, color: '6B7280', fontFace: 'Consolas' } },
  { text: '\n形状库文档', options: { fontSize: 16, color: '374151' } },
  { text: 'docs/shape-libraries/', options: { fontSize: 12, color: '6B7280', fontFace: 'Consolas' } }
], { x: 0.5, y: 1.5, w: 9, h: 5.5, fontFace: '微软雅黑' });

// 幻灯片18：总结
const slide18 = pptx.addSlide();
slide18.background = { color: '1E3A8A' };
slide18.addText('总结', {
  x: 1, y: 1.5, w: 8, h: 0.8,
  fontSize: 44, bold: true, color: 'FFFFFF',
  align: 'center', fontFace: '微软雅黑'
});
slide18.addText('学习心得', {
  x: 1, y: 2.7, w: 8, h: 0.5,
  fontSize: 24, color: 'E0E7FF',
  align: 'center', fontFace: '微软雅黑'
});
slide18.addText('学习编程不仅仅是写代码，更是解决问题的能力、持续学习的能力和创新的能力。', {
  x: 1, y: 3.3, w: 8, h: 1.2,
  fontSize: 18, color: 'FFFFFF', italic: true,
  align: 'center', fontFace: '微软雅黑'
});
slide18.addText('项目成果', {
  x: 1, y: 4.8, w: 8, h: 0.5,
  fontSize: 24, color: 'E0E7FF',
  align: 'center', fontFace: '微软雅黑'
});
slide18.addText([
  { text: '✅ 新增3个画布模块\n', options: { fontSize: 18, color: 'FFFFFF', align: 'center' } },
  { text: '✅ 优化界面交互体验\n', options: { fontSize: 18, color: 'FFFFFF', align: 'center' } },
  { text: '✅ 新增PPT智能编辑器\n', options: { fontSize: 18, color: 'FFFFFF', align: 'center' } },
  { text: '✅ 集成AI分析能力\n', options: { fontSize: 18, color: 'FFFFFF', align: 'center' } },
  { text: '✅ 完善文档系统', options: { fontSize: 18, color: 'FFFFFF', align: 'center' } }
], { x: 1, y: 5.4, w: 8, h: 1.5, fontFace: '微软雅黑' });

// 幻灯片19：致谢
const slide19 = pptx.addSlide();
slide19.addText('致谢', {
  x: 0.5, y: 0.5, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: '1E3A8A',
  fontFace: '微软雅黑'
});
slide19.addText('感谢', {
  x: 0.5, y: 1.5, w: 9, h: 0.6,
  fontSize: 24, bold: true, color: '1F2937',
  fontFace: '微软雅黑'
});
slide19.addText('感谢老师们的悉心指导！', {
  x: 0.5, y: 2.2, w: 9, h: 0.6,
  fontSize: 20, color: '374151',
  fontFace: '微软雅黑'
});
slide19.addText('感谢同学们的支持与帮助！', {
  x: 0.5, y: 2.9, w: 9, h: 0.6,
  fontSize: 20, color: '374151',
  fontFace: '微软雅黑'
});
slide19.addText('虽然这个项目还有很多不完善的地方，但它见证了我的成长。', {
  x: 0.5, y: 4, w: 9, h: 1,
  fontSize: 18, italic: true, color: '6B7280',
  fontFace: '微软雅黑'
});

// 幻灯片20：Q&A
const slide20 = pptx.addSlide();
slide20.background = { color: '1E3A8A' };
slide20.addText('提问与交流', {
  x: 1, y: 2.5, w: 8, h: 1,
  fontSize: 48, bold: true, color: 'FFFFFF',
  align: 'center', fontFace: '微软雅黑'
});
slide20.addText('欢迎各位老师和同学提问！', {
  x: 1, y: 3.7, w: 8, h: 0.6,
  fontSize: 24, color: 'E0E7FF',
  align: 'center', fontFace: '微软雅黑'
});
slide20.addText('谢谢大家！', {
  x: 1, y: 4.5, w: 8, h: 0.6,
  fontSize: 32, bold: true, color: 'FFFFFF',
  align: 'center', fontFace: '微软雅黑'
});

// 保存PPT文件
const outputPath = path.join(__dirname, 'CanvasAnvil项目改造汇报.pptx');
pptx.writeFile({ fileName: outputPath })
  .then(() => {
    console.log('PPT文件已生成：', outputPath);
  })
  .catch(err => {
    console.error('生成PPT文件失败：', err);
  });