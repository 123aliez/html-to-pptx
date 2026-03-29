# html-to-pptx

将 HTML 文件（支持 [Reveal.js](https://revealjs.com/) 演示文稿和普通 HTML 页面）高保真转换为**可编辑**的 PowerPoint (.pptx) 文件。

> 转换后的 PPTX 中所有文本框、表格、形状均可直接编辑，不是截图贴图。

> **适用场景：** 本工具适用于**纯色背景（白板型）**的 HTML 演示文稿。不支持背景图片、复杂渐变背景或视觉特效丰富的模板——这类 PPT 建议直接使用设计软件制作。

## 特性

- **Reveal.js 多页幻灯片** — 自动识别 `Reveal.initialize()` 配置，逐页提取并转换
- **普通 HTML** — 自动包裹为单页幻灯片
- **纯色背景** — 自动检测并保留幻灯片纯色背景（如 `night`、`black` 等主题的纯色背景）
- **文本样式** — 粗体、斜体、下划线、删除线、字体颜色、字号
- **超链接** — 保留 `<a>` 标签的链接地址，在 PPTX 中可点击
- **表格** — 支持 `rowspan` / `colspan` 合并单元格，保留表头背景色
- **图片** — 支持本地图片和远程 URL 图片（自动下载）
- **形状和装饰** — 背景色块、边框、圆角矩形、分隔线
- **列表** — 有序列表和无序列表，自动处理嵌套列表
- **Fragment 元素** — Reveal.js 的 `fragment` 动画元素在导出时全部可见

## 环境要求

| 依赖 | 版本 | 说明 |
|---|---|---|
| Python | 3.8+ | |
| Google Chrome 或 Microsoft Edge | 任意现代版本 | 使用 headless 模式提取页面布局 |
| beautifulsoup4 | >= 4.12 | HTML 解析 |
| python-pptx | >= 1.0 | PPTX 生成 |

## 安装

```bash
pip install -r requirements.txt
```

Chrome 或 Edge 需要已安装在系统默认路径：

- Windows: `C:\Program Files\Google\Chrome\Application\chrome.exe` 或 `C:\Program Files\Microsoft\Edge\Application\msedge.exe`

## 使用

### 命令行

```bash
python generate_enhanced_editable_pptx.py <输入HTML路径> -o <输出PPTX路径>
```

示例：

```bash
# 指定输出文件名
python generate_enhanced_editable_pptx.py slides.html -o slides.pptx

# 指定输出目录（自动生成文件名）
python generate_enhanced_editable_pptx.py slides.html -o output/
```

### Windows 批处理

双击 `generate_enhanced_editable_pptx.bat`，按提示输入 HTML 路径，或直接将 HTML 文件拖拽到 `.bat` 文件上。

## 工作原理

```
HTML 文件
    │
    ▼
┌──────────────────────────────┐
│  1. 解析 HTML 结构            │  识别 Reveal.js 配置或普通 HTML
│  2. 内联外部 CSS 样式表       │  将 <link> 引用的 CSS 嵌入 HTML
│  3. 注入布局提取脚本          │  JavaScript 遍历 DOM 收集每个元素的
│                              │  精确位置、尺寸、字体、颜色等信息
│  4. Chrome Headless 逐页渲染  │  为每张幻灯片启动 headless 浏览器
│                              │  提取渲染后的布局 JSON
│  5. 生成 PPTX                │  用 python-pptx 按布局数据构建
│                              │  文本框、表格、形状、图片
└──────────────────────────────┘
    │
    ▼
可编辑的 PPTX 文件
```

## 已知限制

- **仅支持纯色背景** — 不支持背景图片、渐变背景、视频背景等，渐变会被简化为纯色
- 需要网络连接以加载 CDN 上的 Reveal.js 和主题 CSS（或使用本地文件）
- 不支持 Reveal.js 的垂直幻灯片（nested sections）
- SVG 图形不会被转换

## 许可证

MIT
