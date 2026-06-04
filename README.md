# 日报 AI 自动化框架

> 面向非技术用户的端到端日报自动化系统 —— 丢入数据源，自动生成日报，飞书推送到群。

## 项目简介

这是一个 **AI Agent + Workflow 混合架构** 的日报自动化框架。它通过 LLM 驱动的数据分析师 Agent 理解 Excel 面板结构，利用插件化管线自动完成数据粘贴、公式刷新和日报生成，最后通过飞书 Webhook 推送分析结果。

日常使用只需两步：把 CSV 数据源丢进文件夹 → 双击运行 → 确认 → 完成。

## 功能特性

### 三个场景，覆盖全流程

| 场景 | 入口 | 频率 | 说明 |
|------|------|------|------|
| **AI 入职培训** | `onboard.py` | 一次性 | 自动扫描 Excel 结构 → Agent 理解面板逻辑 → 对话确认 → 生成管线配置 |
| **日常工作流** | `main.py` | 每天 | 沙箱安全预览 → 自动诊断 → 确认后正式运行 → 飞书通知 |
| **Chat BI** | `chat.py` | 随时 | 自然语言数据查询，Agent 自动理解意图并分析数据 |

### 架构亮点

- **Agent + Workflow 混合架构**：ReAct 循环驱动的智能决策 + 固定管线的高效执行，通过文件系统握手解耦
- **沙箱安全机制**：正式运行前先在临时副本上试跑，AI 分析和飞书发送均被拦截，确认后才操作真实文件
- **智能粘贴匹配**：三层匹配策略（表头 Jaccard 相似度 → 文件名 glob → 数据形态），自动将 CSV 数据写入 Excel 对应 Sheet
- **Agent 自诊断**：管线出错时自动收集诊断信息，Agent 交叉排查配置、数据源和 Excel 结构，定位根因并修复
- **插件化设计**：管线步骤可插拔，只需继承 `BasePlugin` 并实现 `run()` 方法
- **多面板独立管理**：每个面板独立目录、独立管线、独立配置，互不干扰

### 技术特性

- 支持 DeepSeek / 阿里百炼双 LLM 提供商，自动检测切换
- win32com 真实刷新 Excel 公式 + openpyxl 读取数值（解决公式不计算问题）
- 三层记忆管理（会话热记忆 / 面板温记忆 / 运行冷记忆），不依赖向量数据库
- 全中文交互，Windows 终端 UTF-8 兼容

## 快速开始

### 环境要求

- Python 3.10+
- Windows（win32com 依赖 Microsoft Excel）
- LLM API Key（DeepSeek 或阿里百炼，二选一）

### 安装

```bash
cd daily_report_automation
pip install -r requirements.txt
```

### 配置环境变量

在 `daily_report_automation/.env` 中配置：

```env
# LLM（二选一）
DEEPSEEK_API_KEY=sk-xxxxx         # DeepSeek 直连
# 或
DASHSCOPE_API_KEY=sk-xxxxx        # 阿里百炼

# 通知
FEISHU_WEBHOOK_URL=https://open.feishu.cn/open-apis/bot/v2/hook/xxxxx
```

### 运行

```bash
# 第一步：入职培训（新面板，仅需一次）
python onboard.py

# 第二步：日常工作流（每天）
python main.py                    # 交互选择面板
python main.py pipeline.json      # 指定面板
python main.py pipeline.json --live  # 定时任务模式

# 随时：数据查询
python chat.py <面板名>

# 辅助：诊断修复
python -m framework.diagnose <面板名>
```

也可以双击根目录的 `.bat` 文件一键启动。

## 项目结构

```
AI自动化工作流/
├── README.md
├── .gitignore
├── AI入职培训.bat                  # 一键启动入职培训
├── ChatBI.bat                      # 一键启动 Chat BI
├── 工作流启动.bat                  # 一键启动日常管线
│
└── daily_report_automation/
    ├── requirements.txt
    ├── onboard.py                  # 场景 A：AI 入职培训
    ├── main.py                     # 场景 B：日常工作流
    ├── chat.py                     # 场景 C：Chat BI
    │
    ├── framework/                  # 核心框架
    │   ├── engine.py               # PipelineEngine：管线执行引擎
    │   ├── agent.py                # UniversalAgent：ReAct 工具调用循环
    │   ├── llm_client.py           # LLM 统一调用入口
    │   ├── plugin_base.py          # BasePlugin + StepResult
    │   ├── sandbox.py              # 沙箱安全机制
    │   ├── config.py               # 管线加载与校验
    │   ├── tools.py                # Agent 工具集（6 个工具）
    │   ├── prompts.py              # Prompt 工程（角色底座 + 场景指令）
    │   ├── scan_excel.py           # Excel 结构扫描
    │   ├── diagnose.py             # Agent 诊断修复入口
    │   └── logger.py               # 结构化日志
    │
    ├── plugins/                    # 管线插件
    │   ├── excel_paster.py         # ① 扫描 + 匹配 + 粘贴
    │   ├── excel_refresh_reader.py # ② win32com 刷新 + 读取
    │   └── ai_analysis_sender.py   # ③ AI 分析 + 飞书发送
    │
    ├── onboarding/                 # 入职培训交互
    │   ├── display.py              # 终端 UI 渲染
    │   └── verify.py               # 7 项自动检查
    │
    ├── tests/                      # 单元测试
    │
    ├── experiments/                # 已配置的面板（场景 A 产出）
    ├── test_data/                  # 测试数据
    └── training_incoming/          # 新面板入职材料
```

## 工作流示意

```
日常运行 (main.py)：

  Step 0: 门禁检查
     ↓
  Step 1: 沙箱预演（操作临时副本，不发通知）
     ↓
  查看结果 → 有误？→ Agent 自动诊断修复 → 回 Step 1
     ↓ 正常
  Step 2: 确认正式运行
     ↓ y
  Step 3: 正式运行（操作真实 Excel → 刷新公式 → AI 分析 → 飞书发送）
     ↓
  ✅ 完成，通知已推送
```

## 技术栈

- **语言**: Python 3.10+
- **LLM**: DeepSeek / 阿里百炼（OpenAI 兼容 API）
- **Excel**: openpyxl（读写）+ win32com（公式刷新）
- **通知**: 飞书 Webhook
- **架构**: ReAct Agent + Pipeline Workflow 混合模式

## License

MIT
