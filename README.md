# Outlook Gemini 邮件助手（Chrome 扩展 · Manifest V3）

**[简体中文](README.md) | [English](README_EN.md)**

一款面向 **Outlook 网页版**（支持 `outlook.office.com`、`outlook.office365.com`、`outlook.live.com`、`outlook.cloud.microsoft`）的开源 Chrome 扩展（Manifest V3）。提供 **4 色邮件列表极速分类打标**、**下方未滚动列表静默预扫**、**`Alt+G` 快捷键按需回复**、**多轮往来时间正序防错乱解析**、**中英文独立模板与落款**，以及**光标直插富文本排版注入**。

底层统一支持 **Google Gemini API**、**DeepSeek 官方 API** 以及任何 **OpenAI 兼容格式 API**（含中转与本地 Ollama/vLLM 等服务）。

---

## 核心特性

1. **多色邮件列表分类 & 特定人物重点标色（支持多标签叠加）**
   - 🔴 **紧急重要**（`⚡ 紧急重要`）：截稿、审批、故障、加急科研或行政事务；
   - 🟡 **待办事项**（`📌 待办`）：需回复确认、填报、参会或跟进的常规工作；
   - 🟣 **特定人物**（`★ <姓名>` / `★ 重点人物`）：发件人或主题/摘要中提及你在「特定重点人物名单」中配置的姓名或邮箱；若同时属于紧急/待办事务，自动叠加显示双标签；
   - 🟢 **购物发票**（`🧾 购物发票`）：订单确认、快递发货、电子发票与账单回执。
2. **极速扫描与下方未滚动区域静默预扫**
   - **0ms 本地快筛**：特定人物与购物发票/验证码优先走本地规则，纯发票/验证码直接跳过大模型调用；
   - **并发微批次 + 轻量加速**：180ms 防抖、首批 6 封快速出标、12 封/批最多 3 路并发、紧凑索引 JSON 输出，并支持自动将重型/推理模型切换至轻量低延迟模型扫描；
   - **600 条持久化缓存 + 下方列表预扫**：进入列表后自动静默向下探查未滚动区域并还原原滚动位置（遇鼠标/键盘操作即刻中止），向下滚动时直接秒出彩色标签。
3. **多轮往来正序还原与“正在回复谁”精准识别**
   - 自动读取写信框真实 **收件人（To）/ 抄送（Cc）** 胶囊及自身账号身份，避免将自己发出的历史邮件误当成对方来信；
   - 无论来信采用顶部回复（Top-posting）、`>` 底部回复（Bottom-posting），还是阅读窗格按“最新在顶/最新在底”排列，均自动按中英文时间戳重排为从早到晚脉络，锁定最新待回目标来信。
4. **中英文双套独立模板、落款与富文本排版直插光标**
   - 根据最新待回来信自动识别中文或英文（亦可在 `Alt+G` 面板右上角手动切换 `[自动 / 中文 / English]`）；
   - 中文默认 `Aptos + 微软雅黑 + 1.6 行高`，英文默认 `Aptos + Calibri + 1.5 行高`；检测到回复框底部已有固定签名档（`#Signature` / `-----------`）时自动避免重复生成占位署名；
   - 在写信/回复正文框任意位置按下 **`Alt+G`** 呼出快捷面板（彻底避开 Outlook 网页版对原生右键菜单的拦截），生成或润色后的内容按扁平 `<div>` 结构**直接插入到当前光标或选区位置**。

---

## 安装与配置

1. 下载或克隆本仓库到本地。
2. 打开 Chrome 浏览器，访问 `chrome://extensions/`，开启右上角 **“开发者模式”**。
3. 点击 **“加载已解压的扩展程序”**，选择本项目根目录 `outlook-gemini-assistant`。
4. 点击浏览器右上角扩展图标打开配置弹窗：
   - **模型与 API**：选择 `Google Gemini API`、`DeepSeek 官方 API` 或 `OpenAI 兼容格式 API`，填写你自己的 API Key 并点击 **“测试连接”** 后保存（所有密钥仅保存在本地 `chrome.storage.local`，不会上传到任何第三方服务器）；
   - **列表扫描**：可自定义特定重点人物名单、4 色分类开关、购物发票关键词与预扫选项；
   - **回复与排版**：可填写“我的姓名或邮箱”，并分别定制中文与英文两套称呼、正文模板、落款与字体行高。

---

## 文件结构

```text
outlook-gemini-assistant/
├── manifest.json          # MV3 扩展清单（permissions, commands, content_scripts）
├── thread-parser.js       # 多轮往来拆解、时间正序重排与回复对象识别
├── llm-utils.js           # 多模型接口适配、0ms 本地规则、双语提示词构建
├── background.js          # Service Worker（快捷键命令、API 代理与模型回退）
├── formatter.js           # Outlook 富文本排版、光标书签与安全 HTML 注入
├── content.js             # 列表监听、并发扫描、下方预扫、Alt+G 快捷面板与 Toast
├── styles.css             # 4 色标签、悬浮 Tooltip 与快捷面板样式（兼容深色模式）
├── popup.html / popup.js  # 扩展配置弹窗界面
├── icons/                 # 扩展图标 (16 / 48 / 128 px)
└── tests/
    ├── extension.test.mjs # Node.js 自动化单元测试
    └── outlook-mock.html  # 本地 Outlook DOM 模拟测试页
```

## 运行测试

需要 Node.js 18+（零第三方依赖）：

```bash
node --check thread-parser.js llm-utils.js background.js formatter.js content.js popup.js
node --test tests/extension.test.mjs
```

## 隐私与安全声明

- 本扩展为纯本地运行的浏览器扩展，不包含任何遥测、统计或后端收集服务。
- 你填写的 API Key 仅存储在本地 `chrome.storage.local` 中，仅在触发邮件扫描、生成回复或润色草稿时由 `background.js` 直接发送至你配置的模型 API 端点。
