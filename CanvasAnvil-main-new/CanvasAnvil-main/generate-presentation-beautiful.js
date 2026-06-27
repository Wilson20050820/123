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

// 定义配色方案
const colors = {
  primary: '1E3A8A',      // 深蓝
  secondary: '3B82F6',    // 亮蓝
  accent: 'F59E0B',       // 橙色
  success: '10B981',      // 绿色
  danger: 'EF4444',       // 红色
  purple: '8B5CF6',       // 紫色
  pink: 'EC4899',         // 粉色
  dark: '1F2937',         // 深灰
  light: 'F3F4F6',        // 浅灰
  white: 'FFFFFF'
};

// 幻灯片1：封面（渐变背景 + 装饰元素）
const slide1 = pptx.addSlide();
// 渐变背景
slide1.background = { 
  color: colors.primary,
  transparency: 0
};
// 装饰圆形
slide1.addShape('ellipse', { x: -1, y: -1, w: 4, h: 4, fill: { color: colors.secondary, transparency: 80 } });
slide1.addShape('ellipse', { x: 7, y: 4, w: 5, h: 5, fill: { color: colors.purple, transparency: 85 } });
slide1.addShape('ellipse', { x: 8, y: -2, w: 3, h: 3, fill: { color: colors.accent, transparency: 90 } });

// 主标题
slide1.addText('CanvasAnvil', {
  x: 0.5, y: 1.8, w: 9, h: 1,
  fontSize: 60, bold: true, color: colors.white,
  align: 'center', fontFace: '微软雅黑'
});
slide1.addText('项目改造汇报', {
  x: 0.5, y: 2.8, w: 9, h: 0.8,
  fontSize: 36, color: colors.accent,
  align: 'center', fontFace: '微软雅黑'
});

// 分隔线
slide1.addShape('line', { 
  x: 3, y: 3.8, w: 4, h: 0, 
  line: { color: colors.accent, width: 3, dashType: 'solid' } 
});

slide1.addText('—— 我的学习与实践之旅 ——', {
  x: 0.5, y: 4.2, w: 9, h: 0.6,
  fontSize: 20, color: 'BFDBFE',
  align: 'center', fontFace: '微软雅黑'
});

// 底部信息
slide1.addText('汇报人：XXX  |  专业：XX专业  |  2026年6月5日', {
  x: 0.5, y: 6.5, w: 9, h: 0.4,
  fontSize: 14, color: '93C5FD',
  align: 'center', fontFace: '微软雅黑'
});

// 幻灯片2：目录（卡片式设计）
const slide2 = pptx.addSlide();
slide2.background = { color: colors.light };

// 标题
slide2.addText('汇报内容', {
  x: 0.5, y: 0.3, w: 9, h: 0.8,
  fontSize: 36, bold: true, color: colors.primary,
  fontFace: '微软雅黑'
});

// 装饰线
slide2.addShape('line', { 
  x: 0.5, y: 1.1, w: 2, h: 0, 
  line: { color: colors.accent, width: 4 } 
});

// 目录卡片
const menuItems = [
  { num: '01', text: '初识项目', color: colors.secondary },
  { num: '02', text: '我的改造之路', color: colors.purple },
  { num: '03', text: '学习收获', color: colors.success },
  { num: '04', text: '遇到的困难与解决', color: colors.pink },
  { num: '05', text: '总结', color: colors.accent }
];

menuItems.forEach((item, index) => {
  const y = 1.5 + index * 1;
  // 卡片背景
  slide2.addShape('roundRect', { 
    x: 0.5, y: y, w: 9, h: 0.85, 
    fill: { color: colors.white },
    shadow: { type: 'outer', blur: 3, offset: 2, angle: 45, opacity: 0.2 }
  });
  // 数字圆圈
  slide2.addShape('ellipse', { 
    x: 0.7, y: y + 0.15, w: 0.55, h: 0.55, 
    fill: { color: item.color }
  });
  slide2.addText(item.num, {
    x: 0.7, y: y + 0.15, w: 0.55, h: 0.55,
    fontSize: 16, bold: true, color: colors.white,
    align: 'center', valign: 'middle', fontFace: 'Arial'
  });
  // 文字
  slide2.addText(item.text, {
    x: 1.5, y: y + 0.2, w: 7, h: 0.5,
    fontSize: 20, color: colors.dark,
    fontFace: '微软雅黑'
  });
});

// 幻灯片3：初识项目
const slide3 = pptx.addSlide();
slide3.background = { color: colors.light };

// 左侧装饰条
slide3.addShape('rect', { x: 0, y: 0, w: 0.15, h: 7.5, fill: { color: colors.primary } });

// 标题
slide3.addText('初识项目', {
  x: 0.5, y: 0.3, w: 9, h: 0.8,
  fontSize: 36, bold: true, color: colors.primary,
  fontFace: '微软雅黑'
});
slide3.addShape('line', { x: 0.5, y: 1.1, w: 2, h: 0, line: { color: colors.accent, width: 4 } });

// 项目背景卡片
slide3.addShape('roundRect', { 
  x: 0.5, y: 1.5, w: 4.2, h: 2.5, 
  fill: { color: colors.white },
  shadow: { type: 'outer', blur: 3, offset: 2, angle: 45, opacity: 0.15 }
});
slide3.addText('项目背景', {
  x: 0.7, y: 1.7, w: 3.8, h: 0.5,
  fontSize: 20, bold: true, color: colors.primary,
  fontFace: '微软雅黑'
});
slide3.addText([
  { text: '✅ 流程图编辑器\n', options: { fontSize: 16, color: colors.dark } },
  { text: '✅ CAD 绘图\n', options: { fontSize: 16, color: colors.dark } },
  { text: '✅ PPT 编辑器', options: { fontSize: 16, color: colors.dark } }
], { x: 0.7, y: 2.3, w: 3.8, h: 1.5, fontFace: '微软雅黑' });

// 我的思考卡片
slide3.addShape('roundRect', { 
  x: 5.3, y: 1.5, w: 4.2, h: 2.5, 
  fill: { color: colors.accent },
  shadow: { type: 'outer', blur: 3, offset: 2, angle: 45, opacity: 0.2 }
});
slide3.addText('💡 我的思考', {
  x: 5.5, y: 1.7, w: 3.8, h: 0.5,
  fontSize: 20, bold: true, color: colors.white,
  fontFace: '微软雅黑'
});
slide3.addText('能不能用我学过的知识，给它增加一些新功能呢？', {
  x: 5.5, y: 2.3, w: 3.8, h: 1.5,
  fontSize: 16, color: colors.white, italic: true,
  fontFace: '微软雅黑'
});

// 底部统计
slide3.addShape('roundRect', { x: 0.5, y: 4.3, w: 2.8, h: 1.2, fill: { color: colors.secondary } });
slide3.addText('3', { x: 0.5, y: 4.4, w: 2.8, h: 0.7, fontSize: 36, bold: true, color: colors.white, align: 'center', fontFace: 'Arial' });
slide3.addText('原有画布', { x: 0.5, y: 5.1, w: 2.8, h: 0.3, fontSize: 14, color: colors.white, align: 'center', fontFace: '微软雅黑' });

slide3.addShape('roundRect', { x: 3.6, y: 4.3, w: 2.8, h: 1.2, fill: { color: colors.purple } });
slide3.addText('5', { x: 3.6, y: 4.4, w: 2.8, h: 0.7, fontSize: 36, bold: true, color: colors.white, align: 'center', fontFace: 'Arial' });
slide3.addText('改造内容', { x: 3.6, y: 5.1, w: 2.8, h: 0.3, fontSize: 14, color: colors.white, align: 'center', fontFace: '微软雅黑' });

slide3.addShape('roundRect', { x: 6.7, y: 4.3, w: 2.8, h: 1.2, fill: { color: colors.success } });
slide3.addText('10+', { x: 6.7, y: 4.4, w: 2.8, h: 0.7, fontSize: 36, bold: true, color: colors.white, align: 'center', fontFace: 'Arial' });
slide3.addText('学习技能', { x: 6.7, y: 5.1, w: 2.8, h: 0.3, fontSize: 14, color: colors.white, align: 'center', fontFace: '微软雅黑' });

// 幻灯片4：改造一标题
const slide4 = pptx.addSlide();
slide4.background = { color: colors.secondary };

// 装饰元素
slide4.addShape('ellipse', { x: -2, y: -2, w: 6, h: 6, fill: { color: colors.primary, transparency: 70 } });
slide4.addShape('ellipse', { x: 7, y: 4, w: 4, h: 4, fill: { color: colors.purple, transparency: 80 } });

// 大标题
slide4.addText('01', {
  x: 0.5, y: 1.5, w: 9, h: 1.2,
  fontSize: 72, bold: true, color: colors.white,
  align: 'center', fontFace: 'Arial', transparency: 30
});
slide4.addText('新增三个画布模块', {
  x: 0.5, y: 2.5, w: 9, h: 1,
  fontSize: 44, bold: true, color: colors.white,
  align: 'center', fontFace: '微软雅黑'
});

// 原因
slide4.addShape('roundRect', { x: 2, y: 4, w: 6, h: 1.5, fill: { color: colors.white, transparency: 90 } });
slide4.addText('旧版只有三个画布，功能不够丰富', {
  x: 2, y: 4.3, w: 6, h: 0.5,
  fontSize: 18, color: colors.white,
  align: 'center', fontFace: '微软雅黑'
});
slide4.addText('学习现有画布实现方式 → 仿照新增', {
  x: 2, y: 4.9, w: 6, h: 0.5,
  fontSize: 16, color: colors.accent,
  align: 'center', fontFace: '微软雅黑'
});

// 幻灯片5：新增的三个画布
const slide5 = pptx.addSlide();
slide5.background = { color: colors.light };
slide5.addShape('rect', { x: 0, y: 0, w: 0.15, h: 7.5, fill: { color: colors.secondary } });

slide5.addText('新增的三个画布', {
  x: 0.5, y: 0.3, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: colors.primary,
  fontFace: '微软雅黑'
});
slide5.addShape('line', { x: 0.5, y: 1, w: 2, h: 0, line: { color: colors.accent, width: 4 } });

// 三个画布卡片
const canvasItems = [
  { 
    title: '海报设计画布', 
    path: 'src/workspaces/poster/workspace/PosterWorkspace.tsx',
    features: '海报尺寸预设、多元素排版、精美模板',
    color: colors.secondary,
    icon: '🎨'
  },
  { 
    title: '信息图画布', 
    path: 'src/workspaces/infographic/workspace/InfographicWorkspace.tsx',
    features: '数据可视化、图表组件、图标库',
    color: colors.purple,
    icon: '📊'
  },
  { 
    title: '产品设计画布', 
    path: 'src/workspaces/product/workspace/ProductWorkspace.tsx',
    features: '产品原型设计、组件库、交互预览',
    color: colors.success,
    icon: '📱'
  }
];

canvasItems.forEach((item, index) => {
  const y = 1.3 + index * 1.9;
  
  // 卡片背景
  slide5.addShape('roundRect', { 
    x: 0.5, y: y, w: 9, h: 1.7, 
    fill: { color: colors.white },
    shadow: { type: 'outer', blur: 4, offset: 2, angle: 45, opacity: 0.15 }
  });
  
  // 左侧色条
  slide5.addShape('rect', { x: 0.5, y: y, w: 0.12, h: 1.7, fill: { color: item.color } });
  
  // 图标圆圈
  slide5.addShape('ellipse', { 
    x: 0.9, y: y + 0.35, w: 1, h: 1, 
    fill: { color: item.color, transparency: 90 }
  });
  slide5.addText(item.icon, {
    x: 0.9, y: y + 0.35, w: 1, h: 1,
    fontSize: 28, align: 'center', valign: 'middle'
  });
  
  // 标题
  slide5.addText(item.title, {
    x: 2.1, y: y + 0.2, w: 7, h: 0.5,
    fontSize: 20, bold: true, color: colors.dark,
    fontFace: '微软雅黑'
  });
  
  // 代码路径
  slide5.addText(item.path, {
    x: 2.1, y: y + 0.7, w: 7, h: 0.35,
    fontSize: 11, color: '6B7280', italic: true,
    fontFace: 'Consolas'
  });
  
  // 功能描述
  slide5.addText(item.features, {
    x: 2.1, y: y + 1.1, w: 7, h: 0.4,
    fontSize: 14, color: '4B5563',
    fontFace: '微软雅黑'
  });
});

// 幻灯片6：画布实现代码
const slide6 = pptx.addSlide();
slide6.background = { color: colors.light };
slide6.addShape('rect', { x: 0, y: 0, w: 0.15, h: 7.5, fill: { color: colors.secondary } });

slide6.addText('画布实现代码', {
  x: 0.5, y: 0.3, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: colors.primary,
  fontFace: '微软雅黑'
});
slide6.addShape('line', { x: 0.5, y: 1, w: 2, h: 0, line: { color: colors.accent, width: 4 } });

// 代码卡片
slide6.addShape('roundRect', { 
  x: 0.5, y: 1.3, w: 9, h: 4, 
  fill: { color: '1E293B' },
  shadow: { type: 'outer', blur: 5, offset: 3, angle: 45, opacity: 0.2 }
});

// 代码顶部装饰
slide6.addShape('ellipse', { x: 0.8, y: 1.5, w: 0.25, h: 0.25, fill: { color: 'EF4444' } });
slide6.addShape('ellipse', { x: 1.15, y: 1.5, w: 0.25, h: 0.25, fill: { color: 'F59E0B' } });
slide6.addShape('ellipse', { x: 1.5, y: 1.5, w: 0.25, h: 0.25, fill: { color: '10B981' } });

slide6.addText(
  "import { CanvasStudioBase } from '@/workspaces/common/CanvasStudioBase'\n\n" +
  "export function PosterWorkspace() {\n" +
  "  return (\n" +
  "    <CanvasStudioBase mode=\"poster\">\n" +
  "      {/* 海报设计画布内容 */}\n" +
  "    </CanvasStudioBase>\n" +
  "  )\n" +
  "}",
  {
    x: 0.7, y: 1.9, w: 8.6, h: 3.2,
    fontSize: 15, color: 'E2E8F0',
    fontFace: 'Consolas',
    align: 'left'
  }
);

// 代码位置标签
slide6.addShape('roundRect', { x: 0.5, y: 5.5, w: 6, h: 0.5, fill: { color: colors.accent } });
slide6.addText('📍 代码位置：src/workspaces/common/CanvasStudioBase.tsx:38', {
  x: 0.6, y: 5.55, w: 5.8, h: 0.4,
  fontSize: 13, bold: true, color: colors.white,
  fontFace: 'Consolas'
});

// 幻灯片7：改造二标题
const slide7 = pptx.addSlide();
slide7.background = { color: colors.purple };

slide7.addShape('ellipse', { x: -2, y: -2, w: 6, h: 6, fill: { color: colors.pink, transparency: 70 } });
slide7.addShape('ellipse', { x: 7, y: 4, w: 4, h: 4, fill: { color: colors.primary, transparency: 80 } });

slide7.addText('02', {
  x: 0.5, y: 1.5, w: 9, h: 1.2,
  fontSize: 72, bold: true, color: colors.white,
  align: 'center', fontFace: 'Arial', transparency: 30
});
slide7.addText('优化界面交互体验', {
  x: 0.5, y: 2.5, w: 9, h: 1,
  fontSize: 44, bold: true, color: colors.white,
  align: 'center', fontFace: '微软雅黑'
});

slide7.addShape('roundRect', { x: 2, y: 4, w: 6, h: 1.5, fill: { color: colors.white, transparency: 90 } });
slide7.addText('旧版界面不够便利，需要优化', {
  x: 2, y: 4.3, w: 6, h: 0.5,
  fontSize: 18, color: colors.white,
  align: 'center', fontFace: '微软雅黑'
});
slide7.addText('学习 Tailwind CSS + UX/UI 设计原则', {
  x: 2, y: 4.9, w: 6, h: 0.5,
  fontSize: 16, color: colors.accent,
  align: 'center', fontFace: '微软雅黑'
});

// 幻灯片8：界面优化内容
const slide8 = pptx.addSlide();
slide8.background = { color: colors.light };
slide8.addShape('rect', { x: 0, y: 0, w: 0.15, h: 7.5, fill: { color: colors.purple } });

slide8.addText('界面优化内容', {
  x: 0.5, y: 0.3, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: colors.primary,
  fontFace: '微软雅黑'
});
slide8.addShape('line', { x: 0.5, y: 1, w: 2, h: 0, line: { color: colors.accent, width: 4 } });

// 三个优化卡片
const optimizeItems = [
  { title: '工具栏重构', path: 'src/workspaces/ppt/ui/button.tsx', desc: '增大按钮尺寸、添加图标、优化悬停效果', icon: '🔧', color: colors.secondary },
  { title: '颜色主题优化', path: 'src/lib/theme.ts', desc: '提高对比度、优化配色方案', icon: '🎨', color: colors.purple },
  { title: '响应式布局', path: 'src/components/layout/AppLayout.tsx', desc: '适配不同屏幕尺寸', icon: '📱', color: colors.success }
];

optimizeItems.forEach((item, index) => {
  const x = 0.5 + index * 3.1;
  
  slide8.addShape('roundRect', { 
    x: x, y: 1.3, w: 2.9, h: 4.5, 
    fill: { color: colors.white },
    shadow: { type: 'outer', blur: 4, offset: 2, angle: 45, opacity: 0.15 }
  });
  
  // 顶部色条
  slide8.addShape('rect', { x: x, y: 1.3, w: 2.9, h: 0.15, fill: { color: item.color } });
  
  // 图标
  slide8.addText(item.icon, {
    x: x, y: 1.7, w: 2.9, h: 1,
    fontSize: 40, align: 'center'
  });
  
  // 标题
  slide8.addText(item.title, {
    x: x + 0.15, y: 2.8, w: 2.6, h: 0.5,
    fontSize: 18, bold: true, color: colors.dark,
    align: 'center', fontFace: '微软雅黑'
  });
  
  // 路径
  slide8.addText(item.path, {
    x: x + 0.15, y: 3.4, w: 2.6, h: 0.6,
    fontSize: 9, color: '6B7280', italic: true,
    align: 'center', fontFace: 'Consolas'
  });
  
  // 描述
  slide8.addText(item.desc, {
    x: x + 0.15, y: 4.1, w: 2.6, h: 1.5,
    fontSize: 12, color: '4B5563',
    align: 'center', fontFace: '微软雅黑'
  });
});

// 幻灯片9：按钮优化代码
const slide9 = pptx.addSlide();
slide9.background = { color: colors.light };
slide9.addShape('rect', { x: 0, y: 0, w: 0.15, h: 7.5, fill: { color: colors.purple } });

slide9.addText('按钮优化代码', {
  x: 0.5, y: 0.3, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: colors.primary,
  fontFace: '微软雅黑'
});
slide9.addShape('line', { x: 0.5, y: 1, w: 2, h: 0, line: { color: colors.accent, width: 4 } });

// 代码卡片
slide9.addShape('roundRect', { 
  x: 0.5, y: 1.3, w: 9, h: 4.5, 
  fill: { color: '1E293B' },
  shadow: { type: 'outer', blur: 5, offset: 3, angle: 45, opacity: 0.2 }
});

slide9.addShape('ellipse', { x: 0.8, y: 1.5, w: 0.25, h: 0.25, fill: { color: 'EF4444' } });
slide9.addShape('ellipse', { x: 1.15, y: 1.5, w: 0.25, h: 0.25, fill: { color: 'F59E0B' } });
slide9.addShape('ellipse', { x: 1.5, y: 1.5, w: 0.25, h: 0.25, fill: { color: '10B981' } });

slide9.addText(
  "export function Button({ children, className, ...props }) {\n" +
  "  return (\n" +
  "    <button\n" +
  "      className={`\n" +
  "        px-4 py-2 text-sm font-medium rounded-lg\n" +
  "        bg-primary hover:bg-primary/90 text-white\n" +
  "        transition-all duration-200 transform hover:scale-105\n" +
  "        shadow-md hover:shadow-lg\n" +
  "      ${className}`}\n" +
  "      {...props}\n" +
  "    >\n" +
  "      {children}\n" +
  "    </button>\n" +
  "  )\n" +
  "}",
  {
    x: 0.7, y: 1.9, w: 8.6, h: 3.8,
    fontSize: 13, color: 'E2E8F0',
    fontFace: 'Consolas',
    align: 'left'
  }
);

// 幻灯片10：改造三标题
const slide10 = pptx.addSlide();
slide10.background = { color: colors.success };

slide10.addShape('ellipse', { x: -2, y: -2, w: 6, h: 6, fill: { color: colors.secondary, transparency: 70 } });
slide10.addShape('ellipse', { x: 7, y: 4, w: 4, h: 4, fill: { color: colors.accent, transparency: 80 } });

slide10.addText('03', {
  x: 0.5, y: 1.5, w: 9, h: 1.2,
  fontSize: 72, bold: true, color: colors.white,
  align: 'center', fontFace: 'Arial', transparency: 30
});
slide10.addText('新增PPT编辑器模块', {
  x: 0.5, y: 2.5, w: 9, h: 1,
  fontSize: 44, bold: true, color: colors.white,
  align: 'center', fontFace: '微软雅黑'
});

slide10.addShape('roundRect', { x: 2, y: 4, w: 6, h: 1.5, fill: { color: colors.white, transparency: 90 } });
slide10.addText('代码位置：pptist-lab/ 目录', {
  x: 2, y: 4.3, w: 6, h: 0.5,
  fontSize: 18, color: colors.white,
  align: 'center', fontFace: '微软雅黑'
});

// 幻灯片11：PPT编辑器功能
const slide11 = pptx.addSlide();
slide11.background = { color: colors.light };
slide11.addShape('rect', { x: 0, y: 0, w: 0.15, h: 7.5, fill: { color: colors.success } });

slide11.addText('PPT编辑器核心功能', {
  x: 0.5, y: 0.3, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: colors.primary,
  fontFace: '微软雅黑'
});
slide11.addShape('line', { x: 0.5, y: 1, w: 2, h: 0, line: { color: colors.accent, width: 4 } });

// 功能卡片
const pptFeatures = [
  { icon: '🔤', title: '24种字体', desc: '中英文字体库', color: colors.secondary },
  { icon: '📐', title: 'LaTeX编辑', desc: '数学公式支持', color: colors.purple },
  { icon: '✏️', title: '手写板', desc: '原笔迹书写', color: colors.success },
  { icon: '📑', title: '8套模板', desc: '精美设计模板', color: colors.accent }
];

pptFeatures.forEach((item, index) => {
  const x = 0.5 + index * 2.35;
  
  slide11.addShape('roundRect', { 
    x: x, y: 1.3, w: 2.15, h: 2.5, 
    fill: { color: colors.white },
    shadow: { type: 'outer', blur: 3, offset: 2, angle: 45, opacity: 0.15 }
  });
  
  slide11.addShape('rect', { x: x, y: 1.3, w: 2.15, h: 0.1, fill: { color: item.color } });
  
  slide11.addText(item.icon, {
    x: x, y: 1.5, w: 2.15, h: 0.8,
    fontSize: 32, align: 'center'
  });
  
  slide11.addText(item.title, {
    x: x + 0.1, y: 2.4, w: 1.95, h: 0.5,
    fontSize: 16, bold: true, color: colors.dark,
    align: 'center', fontFace: '微软雅黑'
  });
  
  slide11.addText(item.desc, {
    x: x + 0.1, y: 2.9, w: 1.95, h: 0.5,
    fontSize: 12, color: '6B7280',
    align: 'center', fontFace: '微软雅黑'
  });
});

// LaTeX代码示例
slide11.addShape('roundRect', { 
  x: 0.5, y: 4.1, w: 9, h: 2.3, 
  fill: { color: '1E293B' },
  shadow: { type: 'outer', blur: 4, offset: 2, angle: 45, opacity: 0.15 }
});

slide11.addShape('ellipse', { x: 0.8, y: 4.3, w: 0.2, h: 0.2, fill: { color: 'EF4444' } });
slide11.addShape('ellipse', { x: 1.1, y: 4.3, w: 0.2, h: 0.2, fill: { color: 'F59E0B' } });
slide11.addShape('ellipse', { x: 1.4, y: 4.3, w: 0.2, h: 0.2, fill: { color: '10B981' } });

slide11.addText(
  "import { renderMathInElement } from 'hfmath'\n\n" +
  "export function renderLatex(element: HTMLElement) {\n" +
  "  renderMathInElement(element, {\n" +
  "    delimiters: [\n" +
  "      { left: '$$', right: '$$', display: true },\n" +
  "      { left: '$', right: '$', display: false }\n" +
  "    ]\n" +
  "  })\n" +
  "}",
  {
    x: 0.7, y: 4.6, w: 8.6, h: 1.7,
    fontSize: 12, color: 'E2E8F0',
    fontFace: 'Consolas',
    align: 'left'
  }
);

// 幻灯片12：改造四标题
const slide12 = pptx.addSlide();
slide12.background = { color: colors.pink };

slide12.addShape('ellipse', { x: -2, y: -2, w: 6, h: 6, fill: { color: colors.purple, transparency: 70 } });
slide12.addShape('ellipse', { x: 7, y: 4, w: 4, h: 4, fill: { color: colors.accent, transparency: 80 } });

slide12.addText('04', {
  x: 0.5, y: 1.5, w: 9, h: 1.2,
  fontSize: 72, bold: true, color: colors.white,
  align: 'center', fontFace: 'Arial', transparency: 30
});
slide12.addText('添加AI分析能力', {
  x: 0.5, y: 2.5, w: 9, h: 1,
  fontSize: 44, bold: true, color: colors.white,
  align: 'center', fontFace: '微软雅黑'
});

slide12.addShape('roundRect', { x: 2, y: 4, w: 6, h: 1.5, fill: { color: colors.white, transparency: 90 } });
slide12.addText('代码位置：api/routes/ppt-ai.ts', {
  x: 2, y: 4.3, w: 6, h: 0.5,
  fontSize: 18, color: colors.white,
  align: 'center', fontFace: '微软雅黑'
});

// 幻灯片13：AI Agent文件
const slide13 = pptx.addSlide();
slide13.background = { color: colors.light };
slide13.addShape('rect', { x: 0, y: 0, w: 0.15, h: 7.5, fill: { color: colors.pink } });

slide13.addText('新增的 AI Agent 文件', {
  x: 0.5, y: 0.3, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: colors.primary,
  fontFace: '微软雅黑'
});
slide13.addShape('line', { x: 0.5, y: 1, w: 2, h: 0, line: { color: colors.accent, width: 4 } });

// Agent卡片
const agentItems = [
  { title: '关键策略看板', path: 'agent/cad/images-agents/key-strategy-board.md', icon: '🎯', color: colors.secondary },
  { title: '总体分析看板', path: 'agent/cad/images-agents/overall-analysis-board.md', icon: '📊', color: colors.purple },
  { title: '深度思考图像', path: 'agent/flow/deep-thinking-image.md', icon: '🧠', color: colors.success }
];

agentItems.forEach((item, index) => {
  const y = 1.3 + index * 1.5;
  
  slide13.addShape('roundRect', { 
    x: 0.5, y: y, w: 9, h: 1.3, 
    fill: { color: colors.white },
    shadow: { type: 'outer', blur: 3, offset: 2, angle: 45, opacity: 0.15 }
  });
  
  slide13.addShape('rect', { x: 0.5, y: y, w: 0.1, h: 1.3, fill: { color: item.color } });
  
  slide13.addText(item.icon, {
    x: 0.8, y: y + 0.3, w: 0.8, h: 0.7,
    fontSize: 28, align: 'center', valign: 'middle'
  });
  
  slide13.addText(item.title, {
    x: 1.8, y: y + 0.2, w: 7, h: 0.5,
    fontSize: 18, bold: true, color: colors.dark,
    fontFace: '微软雅黑'
  });
  
  slide13.addText(item.path, {
    x: 1.8, y: y + 0.7, w: 7, h: 0.4,
    fontSize: 11, color: '6B7280', italic: true,
    fontFace: 'Consolas'
  });
});

// 幻灯片14：改造五标题
const slide14 = pptx.addSlide();
slide14.background = { color: colors.accent };

slide14.addShape('ellipse', { x: -2, y: -2, w: 6, h: 6, fill: { color: colors.success, transparency: 70 } });
slide14.addShape('ellipse', { x: 7, y: 4, w: 4, h: 4, fill: { color: colors.pink, transparency: 80 } });

slide14.addText('05', {
  x: 0.5, y: 1.5, w: 9, h: 1.2,
  fontSize: 72, bold: true, color: colors.white,
  align: 'center', fontFace: 'Arial', transparency: 30
});
slide14.addText('完善形状库文档', {
  x: 0.5, y: 2.5, w: 9, h: 1,
  fontSize: 44, bold: true, color: colors.white,
  align: 'center', fontFace: '微软雅黑'
});

slide14.addShape('roundRect', { x: 2, y: 4, w: 6, h: 1.5, fill: { color: colors.white, transparency: 90 } });
slide14.addText('新增 25 个形状库文档', {
  x: 2, y: 4.3, w: 6, h: 0.5,
  fontSize: 18, color: colors.white,
  align: 'center', fontFace: '微软雅黑'
});
slide14.addText('代码位置：docs/shape-libraries/', {
  x: 2, y: 4.9, w: 6, h: 0.5,
  fontSize: 14, color: colors.primary,
  align: 'center', fontFace: 'Consolas'
});

// 幻灯片15：学习收获
const slide15 = pptx.addSlide();
slide15.background = { color: colors.light };
slide15.addShape('rect', { x: 0, y: 0, w: 0.15, h: 7.5, fill: { color: colors.accent } });

slide15.addText('学习收获', {
  x: 0.5, y: 0.3, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: colors.primary,
  fontFace: '微软雅黑'
});
slide15.addShape('line', { x: 0.5, y: 1, w: 2, h: 0, line: { color: colors.accent, width: 4 } });

// 收获卡片
const gainItems = [
  { title: '技术能力提升', items: ['Vue3 + TypeScript', '前后端接口开发', '模块化设计'], icon: '💻', color: colors.secondary },
  { title: '解决问题的能力', items: ['查文档、看源码', '调试和排查错误', '架构设计理解'], icon: '🔍', color: colors.purple },
  { title: '实践经验', items: ['代码规范', '版本控制', '完整开发流程'], icon: '🚀', color: colors.success }
];

gainItems.forEach((item, index) => {
  const x = 0.5 + index * 3.1;
  
  slide15.addShape('roundRect', { 
    x: x, y: 1.3, w: 2.9, h: 4.5, 
    fill: { color: colors.white },
    shadow: { type: 'outer', blur: 4, offset: 2, angle: 45, opacity: 0.15 }
  });
  
  slide15.addShape('rect', { x: x, y: 1.3, w: 2.9, h: 0.15, fill: { color: item.color } });
  
  slide15.addText(item.icon, {
    x: x, y: 1.6, w: 2.9, h: 0.8,
    fontSize: 36, align: 'center'
  });
  
  slide15.addText(item.title, {
    x: x + 0.15, y: 2.5, w: 2.6, h: 0.5,
    fontSize: 16, bold: true, color: colors.dark,
    align: 'center', fontFace: '微软雅黑'
  });
  
  item.items.forEach((text, i) => {
    slide15.addText('✅ ' + text, {
      x: x + 0.2, y: 3.1 + i * 0.5, w: 2.5, h: 0.4,
      fontSize: 12, color: '4B5563',
      fontFace: '微软雅黑'
    });
  });
});

// 幻灯片16：困难与解决
const slide16 = pptx.addSlide();
slide16.background = { color: colors.light };
slide16.addShape('rect', { x: 0, y: 0, w: 0.15, h: 7.5, fill: { color: colors.danger } });

slide16.addText('遇到的困难与解决方法', {
  x: 0.5, y: 0.3, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: colors.primary,
  fontFace: '微软雅黑'
});
slide16.addShape('line', { x: 0.5, y: 1, w: 2, h: 0, line: { color: colors.accent, width: 4 } });

// 困难卡片
const diffItems = [
  { 
    title: '画布模式切换不生效', 
    problem: '新增的画布模式无法正确切换', 
    solution: '查看 CanvasStudioBase.tsx:38，添加新的模式类型',
    color: colors.secondary
  },
  { 
    title: 'LaTeX渲染不生效', 
    problem: '引入库后无法正常渲染公式', 
    solution: '查阅官方文档，添加 setTimeout 延迟渲染',
    color: colors.purple
  },
  { 
    title: '界面布局错乱', 
    problem: '工具栏按钮在小屏幕上显示异常', 
    solution: '学习 Tailwind CSS 响应式类，添加 md: 前缀',
    color: colors.success
  }
];

diffItems.forEach((item, index) => {
  const y = 1.3 + index * 1.7;
  
  slide16.addShape('roundRect', { 
    x: 0.5, y: y, w: 9, h: 1.5, 
    fill: { color: colors.white },
    shadow: { type: 'outer', blur: 3, offset: 2, angle: 45, opacity: 0.15 }
  });
  
  slide16.addShape('rect', { x: 0.5, y: y, w: 0.1, h: 1.5, fill: { color: item.color } });
  
  slide16.addText(item.title, {
    x: 0.8, y: y + 0.1, w: 8, h: 0.4,
    fontSize: 16, bold: true, color: colors.dark,
    fontFace: '微软雅黑'
  });
  
  slide16.addText('❌ 问题：' + item.problem, {
    x: 0.8, y: y + 0.5, w: 8, h: 0.35,
    fontSize: 12, color: colors.danger,
    fontFace: '微软雅黑'
  });
  
  slide16.addText('✅ 解决：' + item.solution, {
    x: 0.8, y: y + 0.9, w: 8, h: 0.35,
    fontSize: 12, color: colors.success,
    fontFace: '微软雅黑'
  });
});

// 幻灯片17：代码位置汇总
const slide17 = pptx.addSlide();
slide17.background = { color: colors.light };
slide17.addShape('rect', { x: 0, y: 0, w: 0.15, h: 7.5, fill: { color: colors.primary } });

slide17.addText('代码位置汇总', {
  x: 0.5, y: 0.3, w: 9, h: 0.8,
  fontSize: 32, bold: true, color: colors.primary,
  fontFace: '微软雅黑'
});
slide17.addShape('line', { x: 0.5, y: 1, w: 2, h: 0, line: { color: colors.accent, width: 4 } });

// 表格数据
const tableData = [
  ['功能模块', '代码位置'],
  ['海报设计画布', 'src/workspaces/poster/workspace/PosterWorkspace.tsx'],
  ['信息图画布', 'src/workspaces/infographic/workspace/InfographicWorkspace.tsx'],
  ['产品设计画布', 'src/workspaces/product/workspace/ProductWorkspace.tsx'],
  ['画布基类', 'src/workspaces/common/CanvasStudioBase.tsx:38'],
  ['按钮组件', 'src/workspaces/ppt/ui/button.tsx'],
  ['AI分析接口', 'api/routes/ppt-ai.ts'],
  ['PPT编辑器', 'pptist-lab/'],
  ['形状库文档', 'docs/shape-libraries/']
];

slide17.addTable(tableData, {
  x: 0.5, y: 1.3, w: 9, h: 4.5,
  fontFace: '微软雅黑',
  fontSize: 12,
  color: colors.dark,
  border: { type: 'solid', pt: 0.5, color: 'D1D5DB' },
  colW: [2.5, 6.5],
  rowH: 0.45,
  fill: { color: colors.white },
  align: 'left',
  valign: 'middle'
});

// 幻灯片18：总结
const slide18 = pptx.addSlide();
slide18.background = { color: colors.primary };

// 装饰元素
slide18.addShape('ellipse', { x: -1, y: -1, w: 4, h: 4, fill: { color: colors.secondary, transparency: 80 } });
slide18.addShape('ellipse', { x: 7, y: 4, w: 4, h: 4, fill: { color: colors.purple, transparency: 85 } });

slide18.addText('总结', {
  x: 0.5, y: 0.8, w: 9, h: 0.8,
  fontSize: 44, bold: true, color: colors.white,
  align: 'center', fontFace: '微软雅黑'
});

slide18.addText('学习心得', {
  x: 0.5, y: 1.8, w: 9, h: 0.5,
  fontSize: 20, color: colors.accent,
  align: 'center', fontFace: '微软雅黑'
});

slide18.addShape('roundRect', { x: 1, y: 2.4, w: 8, h: 1.2, fill: { color: colors.white, transparency: 90 } });
slide18.addText('学习编程不仅仅是写代码，更是解决问题的能力、\n持续学习的能力和创新的能力。', {
  x: 1, y: 2.5, w: 8, h: 1,
  fontSize: 16, color: colors.white, italic: true,
  align: 'center', fontFace: '微软雅黑'
});

slide18.addText('项目成果', {
  x: 0.5, y: 4, w: 9, h: 0.5,
  fontSize: 20, color: colors.accent,
  align: 'center', fontFace: '微软雅黑'
});

const results = ['新增3个画布模块', '优化界面交互体验', '新增PPT智能编辑器', '集成AI分析能力', '完善文档系统'];
results.forEach((text, index) => {
  const x = 0.5 + index * 1.85;
  slide18.addShape('roundRect', { 
    x: x, y: 4.6, w: 1.7, h: 1.2, 
    fill: { color: colors.white, transparency: 85 }
  });
  slide18.addText('✅', {
    x: x, y: 4.7, w: 1.7, h: 0.5,
    fontSize: 20, align: 'center'
  });
  slide18.addText(text, {
    x: x + 0.05, y: 5.2, w: 1.6, h: 0.5,
    fontSize: 10, color: colors.white,
    align: 'center', fontFace: '微软雅黑'
  });
});

// 幻灯片19：致谢
const slide19 = pptx.addSlide();
slide19.background = { color: colors.light };
slide19.addShape('rect', { x: 0, y: 0, w: 0.15, h: 7.5, fill: { color: colors.success } });

slide19.addText('致谢', {
  x: 0.5, y: 0.3, w: 9, h: 0.8,
  fontSize: 36, bold: true, color: colors.primary,
  fontFace: '微软雅黑'
});
slide19.addShape('line', { x: 0.5, y: 1, w: 2, h: 0, line: { color: colors.accent, width: 4 } });

// 感谢卡片
slide19.addShape('roundRect', { 
  x: 1.5, y: 1.5, w: 7, h: 3.5, 
  fill: { color: colors.white },
  shadow: { type: 'outer', blur: 5, offset: 3, angle: 45, opacity: 0.2 }
});

slide19.addText('🙏', {
  x: 1.5, y: 1.8, w: 7, h: 1,
  fontSize: 48, align: 'center'
});

slide19.addText('感谢老师们的悉心指导！', {
  x: 1.5, y: 2.9, w: 7, h: 0.6,
  fontSize: 22, color: colors.dark,
  align: 'center', fontFace: '微软雅黑'
});

slide19.addText('感谢同学们的支持与帮助！', {
  x: 1.5, y: 3.5, w: 7, h: 0.6,
  fontSize: 22, color: colors.dark,
  align: 'center', fontFace: '微软雅黑'
});

slide19.addText('虽然这个项目还有很多不完善的地方，\n但它见证了我的成长。', {
  x: 1.5, y: 4.3, w: 7, h: 0.6,
  fontSize: 14, color: '6B7280', italic: true,
  align: 'center', fontFace: '微软雅黑'
});

// 幻灯片20：Q&A
const slide20 = pptx.addSlide();
slide20.background = { color: colors.primary };

// 装饰元素
slide20.addShape('ellipse', { x: -2, y: -2, w: 5, h: 5, fill: { color: colors.secondary, transparency: 75 } });
slide20.addShape('ellipse', { x: 7, y: 3, w: 5, h: 5, fill: { color: colors.purple, transparency: 80 } });
slide20.addShape('ellipse', { x: 3, y: 5, w: 3, h: 3, fill: { color: colors.accent, transparency: 85 } });

slide20.addText('❓', {
  x: 0.5, y: 1.5, w: 9, h: 1,
  fontSize: 60, align: 'center'
});

slide20.addText('提问与交流', {
  x: 0.5, y: 2.8, w: 9, h: 1,
  fontSize: 48, bold: true, color: colors.white,
  align: 'center', fontFace: '微软雅黑'
});

slide20.addText('欢迎各位老师和同学提问！', {
  x: 0.5, y: 4, w: 9, h: 0.6,
  fontSize: 20, color: 'BFDBFE',
  align: 'center', fontFace: '微软雅黑'
});

slide20.addShape('roundRect', { x: 3.5, y: 5, w: 3, h: 0.8, fill: { color: colors.accent } });
slide20.addText('谢谢大家！', {
  x: 3.5, y: 5.1, w: 3, h: 0.6,
  fontSize: 24, bold: true, color: colors.white,
  align: 'center', fontFace: '微软雅黑'
});

// 保存PPT文件
const outputPath = path.join(__dirname, 'CanvasAnvil项目改造汇报_美化版.pptx');
pptx.writeFile({ fileName: outputPath })
  .then(() => {
    console.log('PPT文件已生成：', outputPath);
  })
  .catch(err => {
    console.error('生成PPT文件失败：', err);
  });