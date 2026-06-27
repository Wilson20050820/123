
import pptxgen from "pptxgenjs";

const ppt = new pptxgen();

// 配色方案
const colors = {
  dark: '#1E293B',
  light: '#FFFFFF',
  primary: '#3B82F6',
  accent: '#F59E0B',
  gray: '#64748B',
  bgLight: '#F1F5F9',
  codeBg: '#1E293B',
  codeText: '#E2E8F0',
};

// 字体配置
const fonts = {
  title: { name: 'Microsoft YaHei', size: 36, bold: true },
  subtitle: { name: 'Microsoft YaHei', size: 24, bold: true },
  body: { name: 'Microsoft YaHei', size: 20 },
  bullet: { name: 'Microsoft YaHei', size: 18 },
  code: { name: 'Consolas', size: 14 },
  small: { name: 'Microsoft YaHei', size: 16 },
};

// ==================== 第1页：封面 ====================
function addCover() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.dark };

  // 装饰圆形
  slide.addShape('ellipse', { x: -1, y: -1, w: 3, h: 3, fill: { color: colors.primary, transparency: 80 } });
  slide.addShape('ellipse', { x: 8, y: 4, w: 4, h: 4, fill: { color: colors.accent, transparency: 80 } });

  // 主标题
  slide.addText('手写板功能实现原理', {
    x: 0.5, y: 2.2, w: 9, h: 1,
    fontSize: 44, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.light, align: 'center'
  });

  // 副标题
  slide.addText('WritingBoard.vue 代码详解', {
    x: 0.5, y: 3.5, w: 9, h: 0.6,
    fontSize: 24, fontFace: 'Microsoft YaHei',
    color: colors.accent, align: 'center'
  });

  // 文件位置
  slide.addText('文件位置：pptist-lab/src/components/WritingBoard.vue', {
    x: 0.5, y: 4.5, w: 9, h: 0.5,
    fontSize: 16, fontFace: 'Microsoft YaHei',
    color: colors.gray, align: 'center'
  });
}

// ==================== 第2页：功能概览 ====================
function addOverview() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  // 标题
  slide.addText('支持的绘制模式', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  // 四个模式卡片
  const modes = [
    { name: '画笔模式', icon: 'pen', desc: '速度感应，模拟真实书写' },
    { name: '橡皮擦', icon: 'eraser', desc: '圆形区域精准擦除' },
    { name: '荧光笔', icon: 'mark', desc: '半透明高亮效果' },
    { name: '形状绘制', icon: 'shape', desc: '矩形、圆形、箭头' },
  ];

  modes.forEach((mode, i) => {
    const x = 0.5 + (i % 2) * 4.7;
    const y = 1.6 + Math.floor(i / 2) * 2.0;

    slide.addShape('roundRect', {
      x, y, w: 4.3, h: 1.7,
      fill: { color: colors.light },
      line: { color: colors.primary, width: 2 },
      rectRadius: 0.15
    });

    slide.addText(mode.name, {
      x, y: y + 0.3, w: 4.3, h: 0.5,
      fontSize: 22, fontFace: 'Microsoft YaHei', bold: true,
      color: colors.primary, align: 'center', margin: 0
    });

    slide.addText(mode.desc, {
      x, y: y + 0.9, w: 4.3, h: 0.5,
      fontSize: 16, fontFace: 'Microsoft YaHei',
      color: colors.gray, align: 'center', margin: 0
    });
  });
}

// ==================== 第3页：核心技术 ====================
function addCoreTech() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('核心技术：HTML5 Canvas', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  slide.addText('Canvas 是浏览器提供的 2D 绘图 API，支持绑定鼠标和触摸事件，实时绘制图形。', {
    x: 0.5, y: 1.3, w: 9, h: 0.6,
    fontSize: 18, fontFace: 'Microsoft YaHei',
    color: colors.gray, margin: 0
  });

  // 代码块
  slide.addShape('rect', {
    x: 0.5, y: 2.0, w: 9, h: 2.2,
    fill: { color: colors.codeBg }
  });

  const code = `// 初始化 Canvas
const initCanvas = () => {
  ctx = canvasRef.value.getContext('2d')
  canvasRef.value.width = writingBoardRef.value.clientWidth
  canvasRef.value.height = writingBoardRef.value.clientHeight
  
  ctx.lineCap = 'round'    // 线条端点圆润
  ctx.lineJoin = 'round'   // 线条连接处圆润
}`;

  slide.addText(code, {
    x: 0.7, y: 2.2, w: 8.6, h: 1.8,
    fontSize: 14, fontFace: 'Consolas',
    color: colors.codeText, valign: 'middle'
  });

  // 三个关键属性
  const attrs = [
    { name: 'lineCap', value: 'round', desc: '线条端点样式' },
    { name: 'lineJoin', value: 'round', desc: '线条连接处样式' },
    { name: 'lineWidth', value: '可调', desc: '线条粗细' },
  ];

  attrs.forEach((attr, i) => {
    const x = 0.5 + i * 3.1;
    slide.addShape('roundRect', {
      x, y: 4.5, w: 2.9, h: 1.2,
      fill: { color: colors.primary }
    });
    slide.addText(`${attr.name}: ${attr.value}`, {
      x, y: 4.6, w: 2.9, h: 0.5,
      fontSize: 14, fontFace: 'Consolas', bold: true,
      color: colors.light, align: 'center', margin: 0
    });
    slide.addText(attr.desc, {
      x, y: 5.1, w: 2.9, h: 0.4,
      fontSize: 14, fontFace: 'Microsoft YaHei',
      color: colors.light, align: 'center', margin: 0
    });
  });
}

// ==================== 第4页：速度感应原理 ====================
function addSpeedSense() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('速度感应原理', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  slide.addText('通过计算鼠标移动的速度，动态调整线条粗细，实现真实书写效果。', {
    x: 0.5, y: 1.2, w: 9, h: 0.5,
    fontSize: 18, fontFace: 'Microsoft YaHei',
    color: colors.gray, margin: 0
  });

  // 公式卡片
  slide.addShape('roundRect', {
    x: 0.5, y: 1.8, w: 4.2, h: 1.5,
    fill: { color: colors.primary }
  });
  slide.addText('v = s / t', {
    x: 0.5, y: 2.0, w: 4.2, h: 0.6,
    fontSize: 28, fontFace: 'Consolas', bold: true,
    color: colors.light, align: 'center', margin: 0
  });
  slide.addText('速度 = 距离 / 时间', {
    x: 0.5, y: 2.6, w: 4.2, h: 0.5,
    fontSize: 16, fontFace: 'Microsoft YaHei',
    color: colors.light, align: 'center', margin: 0
  });

  // 逻辑说明
  slide.addShape('roundRect', {
    x: 5.0, y: 1.8, w: 4.5, h: 1.5,
    fill: { color: colors.light },
    line: { color: colors.primary, width: 2 }
  });
  slide.addText([
    { text: '速度快 → 线条细', options: { breakLine: true } },
    { text: '速度慢 → 线条粗', options: { breakLine: true } },
    { text: '平滑过渡 → 自然流畅', options: {} }
  ], {
    x: 5.2, y: 2.0, w: 4.1, h: 1.2,
    fontSize: 18, fontFace: 'Microsoft YaHei',
    color: colors.dark, valign: 'middle'
  });

  // 代码
  slide.addShape('rect', {
    x: 0.5, y: 3.6, w: 9, h: 2.0,
    fill: { color: colors.codeBg }
  });

  const code = `const getLineWidth = (s, t) => {
  const v = s / t  // 速度
  if (v <= minV) return maxWidth
  if (v >= maxV) return minWidth
  // 速度越快，线条越细
  return maxWidth - v / maxV * maxWidth
}`;

  slide.addText(code, {
    x: 0.7, y: 3.8, w: 8.6, h: 1.6,
    fontSize: 14, fontFace: 'Consolas',
    color: colors.codeText, valign: 'middle'
  });
}

// ==================== 第5页：橡皮擦原理 ====================
function addEraser() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('橡皮擦实现原理', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  // 原理说明
  slide.addText('使用 clip() 方法创建圆形裁剪区域，然后 clearRect() 清除内容。', {
    x: 0.5, y: 1.2, w: 9, h: 0.5,
    fontSize: 18, fontFace: 'Microsoft YaHei',
    color: colors.gray, margin: 0
  });

  // 代码
  slide.addShape('rect', {
    x: 0.5, y: 1.8, w: 9, h: 2.8,
    fill: { color: colors.codeBg }
  });

  const code = `const erase = (posX, posY) => {
  const radius = props.rubberSize / 2
  
  // 创建圆形裁剪区域
  ctx.save()
  ctx.beginPath()
  ctx.arc(posX, posY, radius, 0, Math.PI * 2)
  ctx.clip()
  
  // 清除裁剪区域内的内容
  ctx.clearRect(0, 0, width, height)
  ctx.restore()
}`;

  slide.addText(code, {
    x: 0.7, y: 2.0, w: 8.6, h: 2.4,
    fontSize: 14, fontFace: 'Consolas',
    color: colors.codeText, valign: 'middle'
  });

  // 关键点
  const points = [
    { key: 'save()', desc: '保存当前状态' },
    { key: 'clip()', desc: '创建裁剪区域' },
    { key: 'clearRect()', desc: '清除内容' },
    { key: 'restore()', desc: '恢复状态' },
  ];

  points.forEach((p, i) => {
    const x = 0.5 + i * 2.4;
    slide.addShape('roundRect', {
      x, y: 4.9, w: 2.2, h: 0.8,
      fill: { color: colors.accent }
    });
    slide.addText(`${p.key}`, {
      x, y: 4.95, w: 2.2, h: 0.35,
      fontSize: 13, fontFace: 'Consolas', bold: true,
      color: colors.light, align: 'center', margin: 0
    });
    slide.addText(p.desc, {
      x, y: 5.3, w: 2.2, h: 0.35,
      fontSize: 12, fontFace: 'Microsoft YaHei',
      color: colors.light, align: 'center', margin: 0
    });
  });
}

// ==================== 第6页：荧光笔原理 ====================
function addMarker() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('荧光笔实现原理', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  // 原理
  slide.addText('使用 Canvas 的 globalCompositeOperation 设置为 xor（异或），实现半透明高亮效果。', {
    x: 0.5, y: 1.2, w: 9, h: 0.5,
    fontSize: 18, fontFace: 'Microsoft YaHei',
    color: colors.gray, margin: 0
  });

  // 代码
  slide.addShape('rect', {
    x: 0.5, y: 1.8, w: 9, h: 1.5,
    fill: { color: colors.codeBg }
  });

  const code = `// 切换画笔模式时更新配置
const updateCtx = () => {
  if (props.model === 'mark') {
    ctx.globalCompositeOperation = 'xor'  // 异或混合
    ctx.globalAlpha = 0.5                 // 半透明
  }
}`;

  slide.addText(code, {
    x: 0.7, y: 2.0, w: 8.6, h: 1.1,
    fontSize: 15, fontFace: 'Consolas',
    color: colors.codeText, valign: 'middle'
  });

  // 两个属性卡片
  const props_list = [
    { name: 'xor', desc: '异或混合模式，叠加时产生高亮效果' },
    { name: 'globalAlpha', desc: '透明度设置，0.5 表示半透明' },
  ];

  props_list.forEach((p, i) => {
    const x = 0.5 + i * 4.7;
    slide.addShape('roundRect', {
      x, y: 3.6, w: 4.4, h: 1.5,
      fill: { color: colors.light },
      line: { color: colors.accent, width: 2 }
    });
    slide.addText(p.name, {
      x, y: 3.8, w: 4.4, h: 0.5,
      fontSize: 20, fontFace: 'Consolas', bold: true,
      color: colors.accent, align: 'center', margin: 0
    });
    slide.addText(p.desc, {
      x: x + 0.2, y: 4.3, w: 4.0, h: 0.6,
      fontSize: 14, fontFace: 'Microsoft YaHei',
      color: colors.dark, align: 'center', margin: 0
    });
  });

  // 效果示意
  slide.addText('效果：画笔经过的地方呈现半透明高亮，像荧光笔标记一样', {
    x: 0.5, y: 5.3, w: 9, h: 0.4,
    fontSize: 16, fontFace: 'Microsoft YaHei',
    color: colors.primary, align: 'center'
  });
}

// ==================== 第7页：形状绘制 ====================
function addShapeDraw() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('形状绘制原理', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  slide.addText('支持矩形、圆形、箭头三种形状，每次移动时恢复初始状态并重绘。', {
    x: 0.5, y: 1.2, w: 9, h: 0.5,
    fontSize: 18, fontFace: 'Microsoft YaHei',
    color: colors.gray, margin: 0
  });

  // 三种形状
  const shapes = [
    { name: '矩形', method: 'ctx.rect()' },
    { name: '圆形', method: 'ctx.ellipse()' },
    { name: '箭头', method: 'ctx.lineTo() + 三角形' },
  ];

  shapes.forEach((s, i) => {
    const x = 0.5 + i * 3.1;
    slide.addShape('roundRect', {
      x, y: 1.8, w: 2.9, h: 1.2,
      fill: { color: colors.primary }
    });
    slide.addText(s.name, {
      x, y: 1.95, w: 2.9, h: 0.5,
      fontSize: 20, fontFace: 'Microsoft YaHei', bold: true,
      color: colors.light, align: 'center', margin: 0
    });
    slide.addText(s.method, {
      x, y: 2.5, w: 2.9, h: 0.4,
      fontSize: 12, fontFace: 'Consolas',
      color: colors.light, align: 'center', margin: 0
    });
  });

  // 代码
  slide.addShape('rect', {
    x: 0.5, y: 3.2, w: 9, h: 2.4,
    fill: { color: colors.codeBg }
  });

  const code = `const drawShape = (currentX, currentY) => {
  // 恢复到按下鼠标时的初始状态
  ctx.putImageData(initialImageData, 0, 0)
  
  // 绘制矩形
  if (props.shapeType === 'rect') {
    ctx.rect(startX, startY, width, height)
  }
  // 绘制圆形
  else if (props.shapeType === 'circle') {
    ctx.ellipse(centerX, centerY, rx, ry, 0, 0, Math.PI * 2)
  }
  // 绘制箭头
  else if (props.shapeType === 'arrow') {
    ctx.moveTo(startX, startY)
    ctx.lineTo(endX, endY)
    // 画三角形箭头
  }
  
  ctx.stroke()
}`;

  slide.addText(code, {
    x: 0.7, y: 3.35, w: 8.6, h: 2.1,
    fontSize: 13, fontFace: 'Consolas',
    color: colors.codeText, valign: 'middle'
  });
}

// ==================== 第8页：事件处理 ====================
function addEventHandling() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('事件处理机制', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  // 三个事件
  const events = [
    {
      name: 'handleMousedown',
      desc: '鼠标按下',
      action: '记录起始位置\n保存初始状态\n开始绘制'
    },
    {
      name: 'handleMousemove',
      desc: '鼠标移动',
      action: '实时更新位置\n绘制/擦除\n形状预览'
    },
    {
      name: 'handleMouseup',
      desc: '鼠标抬起',
      action: '结束绘制\n触发 end 事件'
    },
  ];

  events.forEach((e, i) => {
    const x = 0.5 + i * 3.1;

    slide.addShape('roundRect', {
      x, y: 1.4, w: 2.9, h: 3.2,
      fill: { color: colors.light },
      line: { color: colors.primary, width: 2 }
    });

    slide.addShape('rect', {
      x, y: 1.4, w: 2.9, h: 0.8,
      fill: { color: colors.primary }
    });

    slide.addText(e.name, {
      x, y: 1.5, w: 2.9, h: 0.6,
      fontSize: 14, fontFace: 'Consolas', bold: true,
      color: colors.light, align: 'center', margin: 0
    });

    slide.addText(e.desc, {
      x, y: 2.3, w: 2.9, h: 0.4,
      fontSize: 16, fontFace: 'Microsoft YaHei', bold: true,
      color: colors.dark, align: 'center', margin: 0
    });

    slide.addText(e.action, {
      x: x + 0.2, y: 2.8, w: 2.5, h: 1.6,
      fontSize: 14, fontFace: 'Microsoft YaHei',
      color: colors.gray, align: 'left', valign: 'top'
    });
  });

  // 触摸支持说明
  slide.addShape('roundRect', {
    x: 0.5, y: 4.8, w: 9, h: 0.8,
    fill: { color: colors.accent }
  });
  slide.addText('同时支持鼠标和触摸事件，实现移动端手写功能', {
    x: 0.5, y: 4.9, w: 9, h: 0.6,
    fontSize: 16, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.light, align: 'center', margin: 0
  });
}

// ==================== 第9页：光标跟随 ====================
function addCursor() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('光标跟随效果', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  slide.addText('监听 mousemove 事件，实时更新光标位置，显示对应的工具图标。', {
    x: 0.5, y: 1.2, w: 9, h: 0.5,
    fontSize: 18, fontFace: 'Microsoft YaHei',
    color: colors.gray, margin: 0
  });

  // 代码
  slide.addShape('rect', {
    x: 0.5, y: 1.8, w: 9, h: 2.6,
    fill: { color: colors.codeBg }
  });

  const code = `<template v-if="mouseInCanvas">
  <!-- 橡皮擦光标 -->
  <div class="eraser" v-if="model === 'eraser'"
    :style="{ left: mouse.x - rubberSize/2,
              top: mouse.y - rubberSize/2 }">
  </div>
  
  <!-- 画笔光标 -->
  <div class="pen" v-if="model === 'pen'"
    :style="{ left: mouse.x, top: mouse.y }">
    <IconWrite />
  </div>
</template>`;

  slide.addText(code, {
    x: 0.7, y: 2.0, w: 8.6, h: 2.2,
    fontSize: 14, fontFace: 'Consolas',
    color: colors.codeText, valign: 'middle'
  });

  // 关键点
  const points = [
    { name: 'mouseInCanvas', desc: '判断是否在画布内' },
    { name: 'mouse.x/y', desc: '实时鼠标位置' },
    { name: 'pointer-events: none', desc: '不阻挡鼠标事件' },
  ];

  points.forEach((p, i) => {
    const x = 0.5 + i * 3.1;
    slide.addShape('roundRect', {
      x, y: 4.6, w: 2.9, h: 1.0,
      fill: { color: colors.primary }
    });
    slide.addText(p.name, {
      x, y: 4.7, w: 2.9, h: 0.4,
      fontSize: 13, fontFace: 'Consolas', bold: true,
      color: colors.light, align: 'center', margin: 0
    });
    slide.addText(p.desc, {
      x, y: 5.1, w: 2.9, h: 0.4,
      fontSize: 12, fontFace: 'Microsoft YaHei',
      color: colors.light, align: 'center', margin: 0
    });
  });
}

// ==================== 第10页：技术亮点 ====================
function addHighlights() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('技术亮点总结', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  const highlights = [
    { title: '速度感应', desc: '计算移动速度动态调整线条粗细，模拟真实书写' },
    { title: '平滑绘制', desc: '使用 lineCap/lineJoin: round 实现圆润线条' },
    { title: '精准擦除', desc: 'clip() 方法限制擦除区域，实现圆形橡皮' },
    { title: '高亮效果', desc: 'xor 混合模式 + 半透明实现荧光笔' },
    { title: '形状预览', desc: '保存 ImageData 每次重绘，实现实时预览' },
    { title: '响应式', desc: 'ResizeObserver 监听容器大小变化' },
  ];

  highlights.forEach((h, i) => {
    const x = 0.5 + (i % 3) * 3.1;
    const y = 1.4 + Math.floor(i / 3) * 1.8;

    slide.addShape('roundRect', {
      x, y, w: 2.9, h: 1.5,
      fill: { color: colors.light },
      line: { color: colors.primary, width: 2 }
    });

    slide.addText(h.title, {
      x, y: y + 0.15, w: 2.9, h: 0.45,
      fontSize: 18, fontFace: 'Microsoft YaHei', bold: true,
      color: colors.primary, align: 'center', margin: 0
    });

    slide.addText(h.desc, {
      x: x + 0.15, y: y + 0.65, w: 2.6, h: 0.7,
      fontSize: 12, fontFace: 'Microsoft YaHei',
      color: colors.gray, align: 'center', valign: 'top'
    });
  });
}

// ==================== 第11页：致谢 ====================
function addThankYou() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.dark };

  // 装饰
  slide.addShape('ellipse', { x: -1, y: -1, w: 3, h: 3, fill: { color: colors.primary, transparency: 80 } });
  slide.addShape('ellipse', { x: 8, y: 4, w: 4, h: 4, fill: { color: colors.accent, transparency: 80 } });

  slide.addText('感谢聆听', {
    x: 0.5, y: 2.2, w: 9, h: 1,
    fontSize: 48, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.light, align: 'center'
  });

  slide.addText('THANK YOU', {
    x: 0.5, y: 3.3, w: 9, h: 0.6,
    fontSize: 24, fontFace: 'Arial',
    color: colors.accent, align: 'center'
  });

  slide.addText('如有疑问，欢迎提问交流', {
    x: 0.5, y: 4.2, w: 9, h: 0.5,
    fontSize: 18, fontFace: 'Microsoft YaHei',
    color: colors.gray, align: 'center'
  });
}

// 生成 PPT
addCover();
addOverview();
addCoreTech();
addSpeedSense();
addEraser();
addMarker();
addShapeDraw();
addEventHandling();
addCursor();
addHighlights();
addThankYou();

// 保存文件
ppt.writeFile({ fileName: "writing-board-presentation.pptx" })
  .then(() => console.log("PPT 生成成功: writing-board-presentation.pptx"))
  .catch(err => console.error("生成失败:", err));
