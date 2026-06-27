
# CanvasAnvil PPT编辑器模块 - 软件需求规格说明书

---

## 1. 引言

### 1.1 文档目的

本文档旨在详细描述 CanvasAnvil 项目中新增的 PPT 编辑器模块（ppt-editor）的软件需求。该文档将作为开发、测试和维护的依据，确保所有相关方对需求达成共识。

### 1.2 项目背景

CanvasAnvil 是一个 AI 驱动的 PPT 生成平台。为了提升用户体验和功能完整性，现需新增一个完整的 PPT 编辑器模块，支持对生成的 PPT 进行手动编辑和修改。

### 1.3 范围

本需求文档涵盖以下新增功能：
- 文本元素编辑
- 图片元素管理
- 形状元素绘制
- 表格元素编辑
- 图表元素生成
- 数学公式支持
- 音视频元素嵌入
- 手写板功能集成

---

## 2. 需求概述

### 2.1 功能需求概览

| 序号 | 功能模块 | 需求描述 | 优先级 |
|------|----------|----------|--------|
| 1 | 文本编辑 | 支持文本内容编辑、样式调整（字体、大小、颜色、渐变） | 高 |
| 2 | 图片管理 | 支持图片插入、缩放、裁剪、替换 | 高 |
| 3 | 形状绘制 | 支持矩形、圆形、线条等基本形状 | 高 |
| 4 | 表格编辑 | 支持表格创建、行列增删、样式设置 | 中 |
| 5 | 图表生成 | 支持多种图表类型（柱状图、折线图、饼图等） | 中 |
| 6 | 公式支持 | 支持 LaTeX 数学公式插入和渲染 | 中 |
| 7 | 音视频嵌入 | 支持视频和音频文件的嵌入 | 低 |
| 8 | 手写板 | 支持原笔迹书写和标注 | 中 |

### 2.2 非功能需求

| 类型 | 描述 |
|------|------|
| 性能 | 元素渲染响应时间 < 100ms |
| 兼容性 | 支持主流浏览器（Chrome、Firefox、Safari） |
| 可扩展性 | 支持新元素类型的快速添加 |
| 用户体验 | 拖拽操作流畅，实时预览 |

---

## 3. 用例模型

### 3.1 参与者

| 参与者 | 描述 |
|--------|------|
| 用户 | PPT 编辑器的使用者，进行内容编辑 |
| 系统 | CanvasAnvil 平台，处理编辑操作 |
| AI 服务 | 提供图表生成、内容建议等 AI 能力 |

### 3.2 用例图

```mermaid
flowchart TD
    User -->|编辑文本| System
    User -->|插入图片| System
    User -->|绘制形状| System
    User -->|插入表格| System
    User -->|生成图表| System
    User -->|插入公式| System
    User -->|嵌入音视频| System
    User -->|手写标注| System
    
    System -->|请求图表生成| AIService
    AIService -->|返回图表数据| System
```

### 3.3 用例描述

#### 用例1：编辑文本元素

| 项目 | 描述 |
|------|------|
| 用例名称 | 编辑文本元素 |
| 参与者 | 用户 |
| 前置条件 | 用户已打开 PPT 编辑器 |
| 基本流程 | 1. 用户点击文本元素<br>2. 系统显示文本编辑框<br>3. 用户修改内容和样式<br>4. 系统实时预览修改 |
| 后置条件 | 文本元素更新完成 |

#### 用例2：插入图片

| 项目 | 描述 |
|------|------|
| 用例名称 | 插入图片 |
| 参与者 | 用户 |
| 前置条件 | 用户已打开 PPT 编辑器 |
| 基本流程 | 1. 用户选择插入图片<br>2. 系统显示文件选择对话框<br>3. 用户选择图片文件<br>4. 系统上传并显示图片 |
| 后置条件 | 图片元素添加到画布 |

#### 用例3：生成图表

| 项目 | 描述 |
|------|------|
| 用例名称 | 生成图表 |
| 参与者 | 用户、AI服务 |
| 前置条件 | 用户已打开 PPT 编辑器 |
| 基本流程 | 1. 用户选择图表类型<br>2. 用户输入数据<br>3. 系统调用 AI 服务<br>4. AI 服务返回图表配置<br>5. 系统渲染图表 |
| 后置条件 | 图表元素添加到画布 |

#### 用例4：手写标注

| 项目 | 描述 |
|------|------|
| 用例名称 | 手写标注 |
| 参与者 | 用户 |
| 前置条件 | 用户已打开 PPT 编辑器 |
| 基本流程 | 1. 用户切换到手写模式<br>2. 用户在画布上书写<br>3. 系统记录笔迹轨迹<br>4. 用户结束书写 |
| 后置条件 | 笔迹保存到画布 |

---

## 4. 类模型

### 4.1 核心类图

```mermaid
classDiagram
    class EditorElement {
        <<interface>>
        +id: string
        +type: string
        +x: number
        +y: number
        +w: number
        +h: number
    }
    
    class EditorTextElement {
        +text: string
        +role: string
        +style: PptTextBlockStyle
    }
    
    class EditorImageElement {
        +src: string
        +fit: string
    }
    
    class EditorShapeElement {
        +shape: string
        +fill: string
        +stroke: string
        +strokeWidth: number
    }
    
    class EditorTableElement {
        +rows: string[][]
        +headerRows: number
        +fill: string
        +stroke: string
    }
    
    class EditorChartElement {
        +chartType: string
        +title: string
        +data: EditorChartDatum[]
        +color: string
    }
    
    class EditorFormulaElement {
        +latex: string
        +fontSize: number
        +color: string
    }
    
    class EditorVideoElement {
        +src: string
        +poster: string
        +title: string
    }
    
    class EditorAudioElement {
        +src: string
        +title: string
    }
    
    class EditorSlide {
        +id: string
        +title: string
        +content: string[]
        +description: string
        +note: string
        +layout: string
        +backgroundImageUrl: string
        +elements: EditorElement[]
    }
    
    EditorElement <|-- EditorTextElement
    EditorElement <|-- EditorImageElement
    EditorElement <|-- EditorShapeElement
    EditorElement <|-- EditorTableElement
    EditorElement <|-- EditorChartElement
    EditorElement <|-- EditorFormulaElement
    EditorElement <|-- EditorVideoElement
    EditorElement <|-- EditorAudioElement
    EditorSlide "1" *-- "*" EditorElement : contains
```

### 4.2 类详细说明

#### EditorElement（抽象基类）

| 属性 | 类型 | 描述 |
|------|------|------|
| id | string | 元素唯一标识 |
| type | string | 元素类型 |
| x | number | X 坐标（0-1 相对位置） |
| y | number | Y 坐标（0-1 相对位置） |
| w | number | 宽度（0-1 相对比例） |
| h | number | 高度（0-1 相对比例） |

#### EditorTextElement

| 属性 | 类型 | 描述 |
|------|------|------|
| text | string | 文本内容 |
| role | string | 文本角色（title/tag/body） |
| style | object | 样式配置（字体、大小、颜色等） |

#### EditorChartElement

| 属性 | 类型 | 描述 |
|------|------|------|
| chartType | string | 图表类型（bar/column/line/pie等） |
| title | string | 图表标题 |
| data | array | 图表数据 |
| color | string | 主题颜色 |

#### EditorSlide

| 属性 | 类型 | 描述 |
|------|------|------|
| id | string | 幻灯片唯一标识 |
| title | string | 幻灯片标题 |
| content | array | 内容要点 |
| description | string | 描述信息 |
| note | string | 备注 |
| layout | string | 布局类型 |
| backgroundImageUrl | string | 背景图片 URL |
| elements | array | 元素列表 |

---

## 5. 状态模型

### 5.1 元素编辑状态机

```mermaid
stateDiagram-v2
    [*] --> idle : 初始状态
    
    idle --> selected : 点击元素
    selected --> editing : 双击/编辑
    selected --> dragging : 拖拽开始
    selected --> resizing : 调整大小
    
    editing --> selected : 编辑完成
    editing --> idle : 点击外部
    
    dragging --> selected : 拖拽结束
    dragging --> idle : 拖出画布
    
    resizing --> selected : 调整完成
    resizing --> idle : 点击外部
    
    selected --> deleted : 删除元素
    deleted --> idle : 确认删除
    
    idle --> [*] : 关闭编辑器
```

### 5.2 状态转换说明

| 状态 | 描述 | 触发条件 |
|------|------|----------|
| idle | 空闲状态 | 编辑器初始化、点击外部区域 |
| selected | 元素被选中 | 点击元素 |
| editing | 元素编辑中 | 双击元素、按编辑按钮 |
| dragging | 元素拖拽中 | 鼠标按下并移动 |
| resizing | 元素调整大小中 | 拖动调整控制点 |
| deleted | 元素待删除 | 按删除键 |

---

## 6. 交互模型

### 6.1 文本编辑时序图

```mermaid
sequenceDiagram
    participant User as 用户
    participant Bridge as PptEditorBridge
    participant Element as EditorTextElement
    participant Renderer as TextRenderer
    
    User->>Bridge: 点击文本元素
    Bridge->>Element: 获取元素数据
    Element-->>Bridge: 返回文本内容和样式
    Bridge->>Renderer: 显示编辑框
    User->>Renderer: 修改文本内容
    Renderer->>Element: 更新文本
    Element-->>Renderer: 更新成功
    Renderer->>Bridge: 刷新渲染
    Bridge->>Renderer: 重新渲染元素
```

### 6.2 图表生成时序图

```mermaid
sequenceDiagram
    participant User as 用户
    participant Bridge as PptEditorBridge
    participant Service as ChartService
    participant AI as AIService
    participant Element as EditorChartElement
    
    User->>Bridge: 选择图表类型并输入数据
    Bridge->>Service: 调用图表生成
    Service->>AI: 请求图表配置
    AI-->>Service: 返回图表数据
    Service->>Element: 创建图表元素
    Element-->>Bridge: 返回元素实例
    Bridge->>Bridge: 渲染图表到画布
```

### 6.3 手写板交互时序图

```mermaid
sequenceDiagram
    participant User as 用户
    participant Board as WritingBoard
    participant Canvas as HTMLCanvas
    participant Store as DataStore
    
    User->>Board: 切换手写模式
    Board->>Canvas: 初始化画布
    User->>Canvas: 鼠标按下
    Canvas->>Canvas: 记录起点
    User->>Canvas: 鼠标移动
    Canvas->>Canvas: 绘制轨迹
    User->>Canvas: 鼠标抬起
    Canvas->>Board: 完成绘制
    Board->>Store: 保存笔迹数据
    Store-->>Board: 保存成功
```

---

## 7. 功能需求详细说明

### 7.1 文本编辑功能

#### 7.1.1 功能描述

支持对文本元素进行内容编辑和样式调整。

#### 7.1.2 需求规格

| 需求编号 | 需求描述 | 来源 |
|----------|----------|------|
| FR-001 | 支持文本内容的编辑和修改 | 业务需求 |
| FR-002 | 支持字体选择（中文字体+英文字体） | 业务需求 |
| FR-003 | 支持字体大小调整（12-72pt） | 业务需求 |
| FR-004 | 支持字体颜色设置（RGB/十六进制） | 业务需求 |
| FR-005 | 支持渐变字体效果（双色渐变） | 业务需求 |
| FR-006 | 支持文字描边效果 | 业务需求 |
| FR-007 | 支持文本对齐方式（左/中/右） | 业务需求 |
| FR-008 | 支持行高调整（1.0-2.0） | 业务需求 |

#### 7.1.3 数据结构

```typescript
interface PptTextBlockStyle {
  fontFamily?: string;
  fontSize?: number;
  fontWeight?: number | string;
  fontStyle?: "normal" | "italic";
  color?: string;
  gradientFrom?: string;
  gradientTo?: string;
  strokeColor?: string;
  strokeWidth?: number;
  align?: "left" | "center" | "right";
  lineHeight?: number;
  letterSpacing?: number;
}
```

### 7.2 图片管理功能

#### 7.2.1 功能描述

支持图片的插入、缩放、裁剪和替换。

#### 7.2.2 需求规格

| 需求编号 | 需求描述 | 来源 |
|----------|----------|------|
| FR-009 | 支持从本地选择图片文件 | 业务需求 |
| FR-010 | 支持从URL导入图片 | 业务需求 |
| FR-011 | 支持图片缩放（等比/自由） | 业务需求 |
| FR-012 | 支持图片裁剪 | 业务需求 |
| FR-013 | 支持图片填充模式（cover/contain/stretch） | 业务需求 |
| FR-014 | 支持图片替换 | 业务需求 |

### 7.3 形状绘制功能

#### 7.3.1 功能描述

支持基本形状的绘制和样式设置。

#### 7.3.2 需求规格

| 需求编号 | 需求描述 | 来源 |
|----------|----------|------|
| FR-015 | 支持矩形绘制 | 业务需求 |
| FR-016 | 支持圆形/椭圆绘制 | 业务需求 |
| FR-017 | 支持线条绘制 | 业务需求 |
| FR-018 | 支持多边形绘制 | 业务需求 |
| FR-019 | 支持形状填充颜色设置 | 业务需求 |
| FR-020 | 支持形状边框颜色和宽度设置 | 业务需求 |

### 7.4 表格编辑功能

#### 7.4.1 功能描述

支持表格的创建、编辑和样式设置。

#### 7.4.2 需求规格

| 需求编号 | 需求描述 | 来源 |
|----------|----------|------|
| FR-021 | 支持创建自定义行列数的表格 | 业务需求 |
| FR-022 | 支持插入/删除行 | 业务需求 |
| FR-023 | 支持插入/删除列 | 业务需求 |
| FR-024 | 支持设置表头行 | 业务需求 |
| FR-025 | 支持单元格内容编辑 | 业务需求 |
| FR-026 | 支持表格边框样式设置 | 业务需求 |

### 7.5 图表生成功能

#### 7.5.1 功能描述

支持多种图表类型的生成和配置。

#### 7.5.2 需求规格

| 需求编号 | 需求描述 | 来源 |
|----------|----------|------|
| FR-027 | 支持柱状图（bar/column） | 业务需求 |
| FR-028 | 支持折线图（line） | 业务需求 |
| FR-029 | 支持面积图（area） | 业务需求 |
| FR-030 | 支持饼图/环形图（pie/ring） | 业务需求 |
| FR-031 | 支持散点图（scatter） | 业务需求 |
| FR-032 | 支持雷达图（radar） | 业务需求 |
| FR-033 | 支持图表标题设置 | 业务需求 |
| FR-034 | 支持主题颜色设置 | 业务需求 |

### 7.6 数学公式功能

#### 7.6.1 功能描述

支持 LaTeX 数学公式的插入和渲染。

#### 7.6.2 需求规格

| 需求编号 | 需求描述 | 来源 |
|----------|----------|------|
| FR-035 | 支持 LaTeX 公式输入 | 业务需求 |
| FR-036 | 支持公式字体大小调整 | 业务需求 |
| FR-037 | 支持公式颜色设置 | 业务需求 |
| FR-038 | 支持常见数学符号（分数、根号、积分等） | 业务需求 |

### 7.7 音视频嵌入功能

#### 7.7.1 功能描述

支持视频和音频文件的嵌入和播放控制。

#### 7.7.2 需求规格

| 需求编号 | 需求描述 | 来源 |
|----------|----------|------|
| FR-039 | 支持视频文件嵌入 | 业务需求 |
| FR-040 | 支持音频文件嵌入 | 业务需求 |
| FR-041 | 支持视频封面设置 | 业务需求 |
| FR-042 | 支持音视频标题设置 | 业务需求 |

### 7.8 手写板功能

#### 7.8.1 功能描述

支持原笔迹书写和标注功能。

#### 7.8.2 需求规格

| 需求编号 | 需求描述 | 来源 |
|----------|----------|------|
| FR-043 | 支持画笔模式（速度感应） | 业务需求 |
| FR-044 | 支持橡皮擦模式 | 业务需求 |
| FR-045 | 支持荧光笔模式 | 业务需求 |
| FR-046 | 支持形状绘制（矩形/圆形/箭头） | 业务需求 |
| FR-047 | 支持画笔颜色设置 | 业务需求 |
| FR-048 | 支持画笔粗细调整 | 业务需求 |
| FR-049 | 支持画布清空 | 业务需求 |
| FR-050 | 支持笔迹导出（DataURL） | 业务需求 |

---

## 8. 接口需求

### 8.1 内部接口

#### 8.1.1 元素渲染接口

```typescript
interface PptEditorBridgeProps {
  slide: EditorSlide | null;
  canvasWidth: number;
  canvasHeight: number;
  showElements?: boolean;
  showTextElements?: boolean;
  showImageElements?: boolean;
  showShapeElements?: boolean;
  showTableElements?: boolean;
  showChartElements?: boolean;
  showFormulaElements?: boolean;
  showVideoElements?: boolean;
  showAudioElements?: boolean;
  className?: string;
  emptyState?: React.ReactNode;
  children?: React.ReactNode;
}
```

#### 8.1.2 手写板接口

```typescript
interface WritingBoardExports {
  clearCanvas: () => void;
  getImageDataURL: () => string | undefined;
  setImageDataURL: (imageDataURL: string) => void;
}
```

### 8.2 数据转换接口

#### 8.2.1 CanvasAnvil 导入

```typescript
interface CanvasAnvilSlideLike {
  id: string;
  title: string;
  content: string[];
  description?: string;
  note?: string;
  layout?: string;
}

interface CanvasAnvilRenderLayerLike {
  backgroundImageUrl?: string;
  textBlocks?: PptTextBlock[];
  elements?: PptElement[];
  status?: "pending" | "ready" | "failed";
  error?: string;
}
```

#### 8.2.2 PptistLab 导出

```typescript
interface EditorExportPayload {
  page: PptPage;
  textBlocks: PptTextBlock[];
  elements: PptElement[];
}
```

---

## 9. 数据需求

### 9.1 数据存储

| 数据类型 | 存储方式 | 说明 |
|----------|----------|------|
| 幻灯片数据 | JSON | 存储在 localStorage 或云端 |
| 元素配置 | JSON | 包含位置、样式等信息 |
| 手写笔迹 | Base64 | 导出为图片格式 |
| 图片资源 | URL/Base64 | 外部链接或内嵌 |

### 9.2 数据格式

#### 9.2.1 元素数据格式

```typescript
type EditorElement =
  | EditorTextElement
  | EditorImageElement
  | EditorShapeElement
  | EditorTableElement
  | EditorChartElement
  | EditorFormulaElement
  | EditorVideoElement
  | EditorAudioElement;
```

#### 9.2.2 幻灯片数据格式

```typescript
interface EditorSlide {
  id: string;
  title: string;
  content: string[];
  description?: string;
  note?: string;
  layout?: string;
  backgroundImageUrl?: string;
  elements: EditorElement[];
}
```

---

## 10. 非功能需求

### 10.1 性能需求

| 需求编号 | 需求描述 |
|----------|----------|
| NFR-001 | 元素渲染响应时间 < 100ms |
| NFR-002 | 画布重绘帧率 > 30fps |
| NFR-003 | 图片加载超时时间 < 10s |
| NFR-004 | 图表生成响应时间 < 5s |

### 10.2 兼容性需求

| 需求编号 | 需求描述 |
|----------|----------|
| NFR-005 | 支持 Chrome 100+ |
| NFR-006 | 支持 Firefox 95+ |
| NFR-007 | 支持 Safari 15+ |
| NFR-008 | 支持移动端触摸操作 |

### 10.3 可扩展性需求

| 需求编号 | 需求描述 |
|----------|----------|
| NFR-009 | 支持新元素类型的快速添加 |
| NFR-010 | 支持自定义形状库扩展 |
| NFR-011 | 支持主题样式扩展 |

---

## 11. 测试需求

### 11.1 功能测试

| 测试项 | 测试内容 |
|--------|----------|
| 文本编辑 | 内容修改、样式调整、渐变效果 |
| 图片管理 | 上传、缩放、裁剪、替换 |
| 形状绘制 | 矩形、圆形、线条绘制 |
| 表格编辑 | 创建、行列增删、内容编辑 |
| 图表生成 | 各种图表类型渲染 |
| 公式支持 | LaTeX 渲染、样式调整 |
| 手写板 | 画笔、橡皮、荧光笔、形状 |

### 11.2 性能测试

| 测试项 | 测试内容 |
|--------|----------|
| 渲染性能 | 多元素场景下的响应时间 |
| 拖拽流畅度 | 元素拖拽操作的帧率 |
| 图片加载 | 大图片的加载时间 |

### 11.3 兼容性测试

| 测试项 | 测试内容 |
|--------|----------|
| 浏览器兼容 | 各浏览器下的功能正常性 |
| 移动端兼容 | 触摸操作的可用性 |

---

## 12. 附录

### 12.1 术语表

| 术语 | 定义 |
|------|------|
| EditorElement | 编辑器元素基类 |
| EditorSlide | 编辑器幻灯片 |
| PptEditorBridge | PPT 编辑器桥接组件 |
| WritingBoard | 手写板组件 |
| LaTeX | 数学公式排版语言 |

### 12.2 参考文档

1. CanvasAnvil 项目架构文档
2. pptxgenjs 库文档
3. HTML5 Canvas API 文档

---

**文档版本**: v1.0  
**创建日期**: 2026-06-12  
**作者**: CanvasAnvil 开发团队
