# Kimi in PowerPoint (AI 演示文稿智能助手)

> 类似 Claude in PowerPoint 的专业级 Office 演示文稿 AI 助手，基于 **Kimi API**（Moonshot AI 开放平台与 Kimi Coding 专线）与 **PowerPoint JavaScript API (Office.js)** 深度集成，实现演示文稿全生命周期智能化创作。

![Kimi in PowerPoint](public/assets/icon-128.png)

---

## ✨ 核心特性

1. **🚀 AI 一键全套 PPT 企划与批量生成**
   - 输入任意主题、行业、演讲场景（工作总结汇报、新产品发布会、商业融资路演、技术架构演进等）和页数。
   - Kimi 智能规划全套幻灯片大纲、结构化卡片论点、关键视觉建议与演讲者发言逐字稿（Speaker Notes）。
   - **一键批量创建**：直接在当前 PowerPoint 文档中批量生成精美配色的幻灯片（含标题、副标题、圆角卡片容器、项目符号与演讲备注）。

2. **🎯 单页幻灯片重塑与视觉升维**
   - **一键读取**：实时提取当前选中幻灯片的文本结构与内容。
   - **6 大排版转换模式**：
     - 🗂 **3 栏核心卡片**：将冗长文字重构为 3 个并列论点卡片。
     - ⏱ **4 步演进流程时间线**：转换为横向演进或实施里程碑。
     - ⚖️ **左右双栏对比**：传统模式 vs AI 赋能 / Before vs After 对比矩阵。
     - 🌟 **大字报 / 核心数据高亮**：突出震撼指标与金句标语。
     - 🎙 **演讲逐字稿撰写**：为当前幻灯片量身定制专业口语化发言备注并一键写入。
     - 📊 **智能表格矩阵**：提炼多维结构化数据表格。
   - **Diff 对比与实时应用**：支持替换当前幻灯片或插入为新幻灯片。

3. **🧩 智能版式与组件库**
   - 一键在当前幻灯片中插入预先调优好的高质感形状与版式组件：
     - 3 栏并列特征卡片容器 (3-Column Feature Cards)
     - 4 步演进流程条 (4-Step Process Timeline)
     - 左右双栏对比框 (Dual Comparison Box)
     - 核心金句与大字报 (Hero Big Number Callout)
     - 任务分工与行动项表格 (Action Items Table)

4. **💬 交互式对话共创 (Co-pilot)**
   - 多轮流式问答，可自动附带「当前幻灯片内容」、「选中文本」或「整套 PPT 大纲」作为上下文。
   - 快捷 Prompt 胶囊：一键触发大纲规划、页面美化、演讲稿编写、亮点提炼与地道中英翻译。
   - 消息卡片支持「⚡ 插入当前页」、「➕ 新建幻灯片」、「📋 复制」。

5. **⚡ 双引擎 Kimi API 接入与智能自适应**
   - **Moonshot 开放平台**：支持 `kimi-k2-0905-preview`、`moonshot-v1-8k/32k/128k`、`kimi-latest`。
   - **Kimi Coding 专线**：自动识别 `sk-kimi-` 前缀与 Coding 端点，自适应 `claude-code/0.1.0` 认证协议。
   - **安全与灵活性**：API Key 安全保存在本地浏览器 LocalStorage 中，同时支持 Vercel 环境变量 `MOONSHOT_API_KEY`。

---

## 🛠 技术架构与目录结构

```
kimi-in-powerpoint/
├── api/
│   ├── chat.js              # Kimi AI 流式对话与专线自适应代理 (Vercel Serverless Function)
│   └── models.js            # 动态获取可用模型列表接口
├── public/
│   ├── manifest.xml         # Office 加载项清单文件 (生产版)
│   ├── taskpane.html        # 现代暗色主题任务窗格页面
│   ├── taskpane.css         # 演示文稿设计系统与自适应样式表
│   ├── taskpane.js          # PowerPoint Office.js 原生操作与流式交互逻辑
│   ├── markdown.js          # 轻量级 Markdown 渲染与 PPT 动作解析
│   ├── diff.js              # 页面内容文本差异对比引擎
│   └── assets/              # 高清应用图标集 (16x16, 32x32, 64x64, 80x80, 128x128, 512x512)
├── scripts/
│   ├── dev-server.js        # 本地开发调试服务
│   └── generate-icons.py    # 高质感图标生成脚本
├── install_mac.sh           # macOS PowerPoint 加载项一键旁加载脚本
├── manifest.xml             # 根目录清单
├── manifest.dev.xml         # 本地调试清单
├── vercel.json              # Vercel 部署路由与 Serverless 配置
└── package.json             # 项目元数据与脚本
```

---

## 🚀 快速开始与本地开发

### 1. 启动本地开发服务
```bash
npm run dev
# 或 node scripts/dev-server.js
```
访问 `http://localhost:3000` 即可在浏览器中预览加载项界面。

### 2. 代码与语法校验
```bash
npm run check
```

### 3. 清单验证
```bash
npm run manifest:validate
```

---

## 💻 本地旁加载 (Sideloading) 到 PowerPoint

### macOS 一键安装
```bash
chmod +x install_mac.sh
./install_mac.sh
```
然后打开 Microsoft PowerPoint 应用程序：
1. 新建或打开任意演示文稿。
2. 在功能区「**主页 (Home)**」标签卡最右侧，即可看到「**Kimi AI -> Kimi 演示助手**」按钮。
3. 点击即可在右侧调出 Kimi in PowerPoint 侧边栏。

---

## 🌐 部署至 Vercel

本项目支持一键部署到 Vercel Serverless 平台：

```bash
npm run deploy
```

线上生产服务部署完成后，加载项将自动通过 `https://kimi-in-powerpoint.vercel.app` 提供全量服务。

---

## 📄 开源许可证

本项目基于 [MIT License](LICENSE) 开源。
