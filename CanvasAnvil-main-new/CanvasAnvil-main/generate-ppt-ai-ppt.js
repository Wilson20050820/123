
import pptxgen from "pptxgenjs";

const ppt = new pptxgen();

// 配色方案
const colors = {
  dark: '#1E293B',
  light: '#FFFFFF',
  primary: '#3B82F6',
  accent: '#10B981',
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
};

// ==================== 第1页：封面 ====================
function addCover() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.dark };

  // 装饰圆形
  slide.addShape('ellipse', { x: -1, y: -1, w: 3, h: 3, fill: { color: colors.primary, transparency: 80 } });
  slide.addShape('ellipse', { x: 8, y: 4, w: 4, h: 4, fill: { color: colors.accent, transparency: 80 } });

  // 主标题
  slide.addText('AI 分析能力详解', {
    x: 0.5, y: 2.2, w: 9, h: 1,
    fontSize: 44, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.light, align: 'center'
  });

  // 副标题
  slide.addText('PPT AI 模块代码讲解', {
    x: 0.5, y: 3.5, w: 9, h: 0.6,
    fontSize: 24, fontFace: 'Microsoft YaHei',
    color: colors.accent, align: 'center'
  });

  // 文件位置
  slide.addText('代码位置：src/server/routes/ppt-ai.ts', {
    x: 0.5, y: 4.5, w: 9, h: 0.5,
    fontSize: 16, fontFace: 'Microsoft YaHei',
    color: colors.gray, align: 'center'
  });
}

// ==================== 第2页：新增功能 ====================
function addFeatures() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('新增功能概览', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  const features = [
    { title: '文本对话', desc: 'AI 理解自然语言，生成 PPT 大纲和内容', color: colors.primary },
    { title: '图片生成', desc: '根据描述自动生成 PPT 页面图片', color: colors.accent },
    { title: '多提供商支持', desc: '支持 OpenAI、Kimi、阿里云等多种 AI 服务', color: '#F59E0B' },
  ];

  features.forEach((feature, i) => {
    const x = 0.5 + i * 3.1;
    
    slide.addShape('roundRect', {
      x, y: 1.4, w: 2.9, h: 2.0,
      fill: { color: colors.light },
      line: { color: feature.color, width: 2 }
    });

    slide.addShape('rect', {
      x, y: 1.4, w: 2.9, h: 0.6,
      fill: { color: feature.color }
    });

    slide.addText(feature.title, {
      x, y: 1.5, w: 2.9, h: 0.4,
      fontSize: 18, fontFace: 'Microsoft YaHei', bold: true,
      color: colors.light, align: 'center', margin: 0
    });

    slide.addText(feature.desc, {
      x: x + 0.15, y: 2.2, w: 2.6, h: 1.0,
      fontSize: 14, fontFace: 'Microsoft YaHei',
      color: colors.dark, align: 'center', valign: 'top'
    });
  });
}

// ==================== 第3页：API路由入口 ====================
function addApiRoute() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('API 路由入口', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  slide.addText('文件位置：src/server/routes/ppt-ai.ts', {
    x: 0.5, y: 1.2, w: 9, h: 0.5,
    fontSize: 16, fontFace: 'Microsoft YaHei',
    color: colors.gray, margin: 0
  });

  // 代码块
  slide.addShape('rect', {
    x: 0.5, y: 1.8, w: 9, h: 2.5,
    fill: { color: colors.codeBg }
  });

  const code = `type PptAIRequestBody =
    | { 
        kind: "chat"; 
        aiConfig; 
        messages; 
        model 
      }
    | { 
        kind: "image"; 
        aiConfig; 
        prompt; 
        referenceImageUrl; 
        model 
      }`;

  slide.addText(code, {
    x: 0.7, y: 2.0, w: 8.6, h: 2.1,
    fontSize: 14, fontFace: 'Consolas',
    color: colors.codeText, valign: 'middle'
  });

  // 两种请求类型
  const types = [
    { kind: 'chat', desc: '文本对话请求' },
    { kind: 'image', desc: '图片生成请求' },
  ];

  types.forEach((t, i) => {
    const x = 0.5 + i * 4.7;
    slide.addShape('roundRect', {
      x, y: 4.5, w: 4.4, h: 0.8,
      fill: { color: colors.primary }
    });
    slide.addText(`kind: "${t.kind}"`, {
      x, y: 4.6, w: 4.4, h: 0.6,
      fontSize: 16, fontFace: 'Consolas', bold: true,
      color: colors.light, align: 'center', margin: 0
    });
  });
}

// ==================== 第4页：AI提供商注册 ====================
function addProviderRegistry() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('AI 提供商注册', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  slide.addText('文件位置：src/lib/ai/provider-registry.ts', {
    x: 0.5, y: 1.2, w: 9, h: 0.5,
    fontSize: 16, fontFace: 'Microsoft YaHei',
    color: colors.gray, margin: 0
  });

  // 代码块
  slide.addShape('rect', {
    x: 0.5, y: 1.8, w: 9, h: 2.2,
    fill: { color: colors.codeBg }
  });

  const code = `export const TEXT_PROVIDER_OPTIONS = [
  { id: "openai", label: "OpenAI" },
  { id: "ollama", label: "Ollama" },
  { id: "deepseek", label: "DeepSeek" },
  { id: "kimi", label: "Kimi" },
  { id: "aliyun", label: "Alibaba Bailian" },
  { id: "google", label: "Google" },
  { id: "anthropic", label: "Anthropic" },
];`;

  slide.addText(code, {
    x: 0.7, y: 2.0, w: 8.6, h: 1.8,
    fontSize: 14, fontFace: 'Consolas',
    color: colors.codeText, valign: 'middle'
  });

  // 提供商数量统计
  slide.addShape('roundRect', {
    x: 0.5, y: 4.2, w: 9, h: 0.8,
    fill: { color: colors.accent }
  });
  slide.addText('支持 13+ 文本提供商 | 5+ 图片提供商', {
    x: 0.5, y: 4.3, w: 9, h: 0.6,
    fontSize: 18, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.light, align: 'center', margin: 0
  });
}

// ==================== 第5页：AI网关处理 ====================
function addGateway() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('AI 网关处理', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  slide.addText('文件位置：src/lib/ai/gateway.ts', {
    x: 0.5, y: 1.2, w: 9, h: 0.5,
    fontSize: 16, fontFace: 'Microsoft YaHei',
    color: colors.gray, margin: 0
  });

  // 代码块
  slide.addShape('rect', {
    x: 0.5, y: 1.8, w: 9, h: 2.0,
    fill: { color: colors.codeBg }
  });

  const code = `// 文本生成
const content = await generateTextThroughGateway({
  channel: textChannel,
  messages,
});

// 图片生成
const url = await generateImageThroughGateway({
  channel: imageChannel,
  prompt,
  referenceImageUrl,
});`;

  slide.addText(code, {
    x: 0.7, y: 2.0, w: 8.6, h: 1.6,
    fontSize: 15, fontFace: 'Consolas',
    color: colors.codeText, valign: 'middle'
  });

  // 网关作用
  const roles = [
    { title: '统一管理', desc: '管理不同提供商的 API 调用' },
    { title: '数据转换', desc: '处理各种格式的数据转换' },
    { title: '错误处理', desc: '提供统一的错误处理' },
  ];

  roles.forEach((role, i) => {
    const x = 0.5 + i * 3.1;
    slide.addShape('roundRect', {
      x, y: 4.0, w: 2.9, h: 0.9,
      fill: { color: colors.light },
      line: { color: colors.primary, width: 2 }
    });
    slide.addText(role.title, {
      x, y: 4.1, w: 2.9, h: 0.35,
      fontSize: 16, fontFace: 'Microsoft YaHei', bold: true,
      color: colors.primary, align: 'center', margin: 0
    });
    slide.addText(role.desc, {
      x, y: 4.5, w: 2.9, h: 0.35,
      fontSize: 13, fontFace: 'Microsoft YaHei',
      color: colors.gray, align: 'center', margin: 0
    });
  });
}

// ==================== 第6页：适配器模式 ====================
function addAdapterPattern() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('适配器模式', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  slide.addText('不同 AI 提供商的 API 格式不同，网关负责统一转换', {
    x: 0.5, y: 1.2, w: 9, h: 0.5,
    fontSize: 18, fontFace: 'Microsoft YaHei',
    color: colors.gray, margin: 0
  });

  // 代码块
  slide.addShape('rect', {
    x: 0.5, y: 1.8, w: 9, h: 2.8,
    fill: { color: colors.codeBg }
  });

  const code = `// OpenAI 格式
{ model: "gpt-4", messages: [...] }

// Google Gemini 格式  
{ contents: [{ parts: [{ text: "..." }] }] }

// Anthropic 格式
{ model: "claude-3", messages: [...] }`;

  slide.addText(code, {
    x: 0.7, y: 2.0, w: 8.6, h: 2.4,
    fontSize: 14, fontFace: 'Consolas',
    color: colors.codeText, valign: 'middle'
  });

  // 适配器模式说明
  slide.addShape('roundRect', {
    x: 0.5, y: 4.8, w: 9, h: 0.8,
    fill: { color: colors.primary }
  });
  slide.addText('适配器模式：统一接口，隐藏差异', {
    x: 0.5, y: 4.9, w: 9, h: 0.6,
    fontSize: 18, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.light, align: 'center', margin: 0
  });
}

// ==================== 第7页：模型能力识别 ====================
function addModelDetection() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('模型能力识别', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  slide.addText('系统自动识别模型是否支持视觉功能', {
    x: 0.5, y: 1.2, w: 9, h: 0.5,
    fontSize: 18, fontFace: 'Microsoft YaHei',
    color: colors.gray, margin: 0
  });

  // 代码块
  slide.addShape('rect', {
    x: 0.5, y: 1.8, w: 9, h: 2.0,
    fill: { color: colors.codeBg }
  });

  const code = `const TEXT_VISION_RULES = [
  { provider: "openai", patterns: [/gpt-4o/i, /o1/i] },
  { provider: "google", patterns: [/gemini/i] },
  { provider: "anthropic", patterns: [/claude/i] },
];`;

  slide.addText(code, {
    x: 0.7, y: 2.0, w: 8.6, h: 1.6,
    fontSize: 15, fontFace: 'Consolas',
    color: colors.codeText, valign: 'middle'
  });

  // 支持视觉的模型
  const models = ['GPT-4o', 'GPT-4.1', 'Gemini', 'Claude 3'];
  
  models.forEach((model, i) => {
    const x = 0.5 + i * 2.4;
    slide.addShape('roundRect', {
      x, y: 4.0, w: 2.2, h: 0.8,
      fill: { color: colors.accent }
    });
    slide.addText(model, {
      x, y: 4.1, w: 2.2, h: 0.6,
      fontSize: 16, fontFace: 'Microsoft YaHei', bold: true,
      color: colors.light, align: 'center', margin: 0
    });
  });
}

// ==================== 第8页：图片格式统一 ====================
function addImageFormat() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('图片格式统一', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  slide.addText('不同提供商返回的图片格式可能不同，统一转换为 base64', {
    x: 0.5, y: 1.2, w: 9, h: 0.5,
    fontSize: 18, fontFace: 'Microsoft YaHei',
    color: colors.gray, margin: 0
  });

  // 代码块
  slide.addShape('rect', {
    x: 0.5, y: 1.8, w: 9, h: 2.2,
    fill: { color: colors.codeBg }
  });

  const code = `async function convertRemoteImageToDataUrl(url) {
  if (url.startsWith("data:image")) return url;
  const response = await fetch(url);
  const buffer = Buffer.from(await response.arrayBuffer());
  return \`data:\${contentType};base64,\${buffer.toString("base64")}\`;
}`;

  slide.addText(code, {
    x: 0.7, y: 2.0, w: 8.6, h: 1.8,
    fontSize: 14, fontFace: 'Consolas',
    color: colors.codeText, valign: 'middle'
  });

  // 转换流程
  const steps = [
    { step: '1', desc: '检查是否已为 base64' },
    { step: '2', desc: '获取远程图片' },
    { step: '3', desc: '转换为 Buffer' },
    { step: '4', desc: '编码为 base64' },
  ];

  steps.forEach((s, i) => {
    const x = 0.5 + i * 2.4;
    slide.addShape('roundRect', {
      x, y: 4.2, w: 2.2, h: 0.9,
      fill: { color: colors.light },
      line: { color: colors.primary, width: 2 }
    });
    slide.addText(s.step, {
      x, y: 4.3, w: 2.2, h: 0.35,
      fontSize: 16, fontFace: 'Microsoft YaHei', bold: true,
      color: colors.primary, align: 'center', margin: 0
    });
    slide.addText(s.desc, {
      x, y: 4.7, w: 2.2, h: 0.35,
      fontSize: 12, fontFace: 'Microsoft YaHei',
      color: colors.gray, align: 'center', margin: 0
    });
  });
}

// ==================== 第9页：工作流程 ====================
function addWorkflow() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('工作流程', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  const steps = [
    { title: '用户输入需求', color: colors.primary },
    { title: 'API 接收请求', color: colors.accent },
    { title: '配置 AI 参数', color: '#F59E0B' },
    { title: '调用 AI 网关', color: colors.primary },
    { title: '适配器转换', color: colors.accent },
    { title: '返回结果', color: '#F59E0B' },
  ];

  // 绘制流程线
  for (let i = 0; i < steps.length - 1; i++) {
    const x1 = 1.6 + i * 1.4;
    const x2 = x1 + 1.4;
    slide.addShape('line', {
      x: x1 + 0.45, y: 2.5,
      w: 0.5, h: 0,
      line: { color: colors.gray, width: 3 }
    });
    slide.addShape('triangle', {
      x: x2 - 0.15, y: 2.42, w: 0.15, h: 0.15,
      fill: { color: colors.gray }
    });
  }

  steps.forEach((step, i) => {
    const x = 0.5 + i * 1.4;
    slide.addShape('roundRect', {
      x, y: 1.4, w: 1.3, h: 1.8,
      fill: { color: step.color }
    });
    slide.addText(step.title, {
      x, y: 1.6, w: 1.3, h: 1.4,
      fontSize: 12, fontFace: 'Microsoft YaHei', bold: true,
      color: colors.light, align: 'center', valign: 'middle'
    });
  });

  // 文件位置对应
  const files = [
    { step: 'API', file: 'ppt-ai.ts' },
    { step: '配置', file: 'provider-registry.ts' },
    { step: '网关', file: 'gateway.ts' },
  ];

  files.forEach((f, i) => {
    const x = 1.0 + i * 3.3;
    slide.addShape('roundRect', {
      x, y: 3.5, w: 3.1, h: 0.8,
      fill: { color: colors.light },
      line: { color: colors.gray, width: 1 }
    });
    slide.addText(`${f.step} → ${f.file}`, {
      x, y: 3.6, w: 3.1, h: 0.6,
      fontSize: 14, fontFace: 'Consolas',
      color: colors.dark, align: 'center', margin: 0
    });
  });
}

// ==================== 第10页：技术亮点 ====================
function addHighlights() {
  const slide = ppt.addSlide();
  slide.background = { color: colors.bgLight };

  slide.addText('技术亮点', {
    x: 0.5, y: 0.4, w: 9, h: 0.8,
    fontSize: 36, fontFace: 'Microsoft YaHei', bold: true,
    color: colors.dark, margin: 0
  });

  const highlights = [
    { title: '多提供商支持', desc: '一行配置切换不同 AI 服务', color: colors.primary },
    { title: '统一错误处理', desc: '不同提供商的错误格式统一处理', color: colors.accent },
    { title: '自定义扩展', desc: '支持配置自己的 AI 服务', color: '#F59E0B' },
  ];

  highlights.forEach((h, i) => {
    const x = 0.5 + i * 3.1;
    slide.addShape('roundRect', {
      x, y: 1.4, w: 2.9, h: 2.0,
      fill: { color: colors.light },
      line: { color: h.color, width: 2 }
    });
    slide.addShape('rect', {
      x, y: 1.4, w: 2.9, h: 0.6,
      fill: { color: h.color }
    });
    slide.addText(h.title, {
      x, y: 1.5, w: 2.9, h: 0.4,
      fontSize: 18, fontFace: 'Microsoft YaHei', bold: true,
      color: colors.light, align: 'center', margin: 0
    });
    slide.addText(h.desc, {
      x: x + 0.15, y: 2.2, w: 2.6, h: 1.0,
      fontSize: 14, fontFace: 'Microsoft YaHei',
      color: colors.dark, align: 'center', valign: 'top'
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
addFeatures();
addApiRoute();
addProviderRegistry();
addGateway();
addAdapterPattern();
addModelDetection();
addImageFormat();
addWorkflow();
addHighlights();
addThankYou();

// 保存文件
ppt.writeFile({ fileName: "ppt-ai-presentation.pptx" })
  .then(() => console.log("PPT 生成成功: ppt-ai-presentation.pptx"))
  .catch(err => console.error("生成失败:", err));
