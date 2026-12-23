# 本地 AI 电脑助手（Local AI PC Agent）

一个运行在你自己 Windows 电脑上的本地桌面 Agent：基于 [Ollama](https://ollama.com) 在本地对话，能操作电脑、联网检索、读写文件、写代码建项目、生成文档，并支持本地知识库。对话、知识库和文件默认都留在本机。

当前版本：**v3.9.4**

![主界面](docs/screenshots/main.png)

## 功能特性

### 对话与上下文

- 本地 Ollama 模型对话，流式输出，实时显示 token 与生成速度
- 支持思考过程展示与用时统计，回答区支持 Markdown 渲染
- 上下文长度可选：自动（按显存）/ 4k / 8k / 16k / 32k
- 自动总结上下文记忆，长对话自动压缩早期消息
- 多会话卡片：搜索、置顶、重命名、删除，输入草稿自动保存
- 斜杠命令：`/new` `/clear` `/plan` `/auto` `/shell` `/kb` `/usage` `/ctx` `/export` `/model` `/settings` `/help`
- 中英文界面随时切换（设置 → 偏好设置 → 界面语言），语言设置自动保存
- 一键导出对话为 Markdown

### 电脑操作与任务执行

- 打开程序 / 网址 / 文件，启动用户在设置中授权的本机软件
- 截图、视觉分析（需要视觉模型）、鼠标点击与滚动、键盘输入与快捷键
- 文件与目录读写、精确替换、diff 预览、自动备份与撤销
- 新建代码项目（`main.c` + `README.md` + VS Code 配置），用 VS Code 打开并调用 gcc 做语法检查
- 生成 `.docx` / `.md` / `.txt` 文档，`.docx` 支持插图
- 联网搜索与网页正文抓取（仅在调用相关工具时联网）
- 长文自动分段：先出大纲再分段生成，最后合并为 Word 文档
- 执行模式三档：标准（工具需确认）/ 计划（只给方案不执行）/ 自动执行；默认不开启命令执行

### 模型与本机资源

- 按显存 / 内存自动推荐适合本机的模型
- **一键安装 Ollama + 模型**：下载官方 Ollama 安装包并校验 Ollama Inc. 数字签名，静默安装、启动 Ollama、拉取模型并自动切换
- 模型常驻（`keep_alive: 30m`），减少重复加载等待
- 实时显示 CPU / 内存 / GPU / 显存占用与温度
- 右上角「清理缓存」：清理残留临时解压文件与 AI 截图，不影响会话、知识库和产物

### 本地知识库

- 添加文件或文件夹（txt、md、docx、pdf、csv、json 及常见代码文件）
- 自动切片建索引；有 `nomic-embed-text` 时使用向量语义检索，没有则回退关键词匹配
- 回答时只取最相关片段拼入提示词，并标注参考了哪些文件
- 索引保存在本地，资料不上传

## 界面预览

| 设置与一键安装模型 | 知识库 |
| --- | --- |
| ![设置页](docs/screenshots/settings.png) | ![知识库](docs/screenshots/knowledge-base.png) |

| 上下文用量 | 项目文件 |
| --- | --- |
| ![上下文用量](docs/screenshots/context-usage.png) | ![项目文件](docs/screenshots/files.png) |

更多界面见 [`docs/screenshots/`](docs/screenshots/)。

## 系统要求

- Windows 10 / 11（64 位）
- 使用发布版 exe 不需要安装 Python
- 源码运行：Python 3.10+（开发环境为 Python 3.13）
- 建议 NVIDIA 显卡 6 GB 显存以上；没有独显也能用小参数模型
- 磁盘空间：Ollama 安装约 2 GB，7B 模型约 4~5 GB，请预留足够空间

## 快速开始

### 方式一：下载发布版 exe

1. 打开仓库的 **Releases** 页面，下载最新版 `LocalAIAgent.exe`
2. 双击运行。首次启动会自动检测本机 Ollama，未安装时可在「设置 → 适合本机的模型」点击 **一键安装 Ollama + 推荐模型**
3. 等待下载完成后，回到对话区直接提问即可

> 当前版本是便携式程序：配置、会话、日志、知识库、截图和修改备份都写在 exe 所在目录。请把它放在你有写入权限的文件夹（例如 `D:\LocalAIAgent\` 或桌面），不要直接放在 `C:\Program Files` 下。

### 方式二：源码运行

```powershell
git clone <你的仓库地址>
cd LocalAIAgent-release
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python local_ai_agent.py
```

可选：安装 Ollama 并提前拉取模型：

```powershell
ollama pull qwen2.5-coder:7b
```

## 配置文件与本地数据

程序会在自身所在目录生成以下内容（均为本地文件）：

| 路径 | 用途 |
| --- | --- |
| `agent_config.json` | 程序设置（模型、窗口位置、目录等） |
| `sessions/*.json` | 每个会话的聊天记录、草稿和记忆 |
| `chats/*.md` | 每轮对话自动生成的 Markdown 记录 |
| `agent_log.csv` | 每轮 token 用量与速度记录 |
| `knowledge/` | 知识库索引 `kb_index.json` |
| `screenshots/` | AI 截图工具生成的图片 |
| `backups/` | 修改文件前的自动备份（供撤销） |

这些文件已被 `.gitignore` 忽略，不会被提交到仓库。

## 权限与安全说明

本程序是一个电脑操作 Agent，会在你授权后执行以下操作：

- 读取和写入你指定项目 / 目录中的文件
- 启动本机程序、打开网址
- 模拟鼠标与键盘
- 在开启「允许执行命令」后运行 Shell 命令

安全机制：

- 高风险工具执行前弹出「操作确认」窗口，可查看文件 diff 或参数
- 提供「本次会话对该工具不再询问」选项
- 默认关闭命令执行，默认使用「标准」模式
- 本机软件启动需要在设置中勾选允许清单
- 自动执行模式会跳过确认，使用前请确认任务来源可信

**请勿在自动执行模式下执行来源不明的任务。** 本软件按 MIT 协议开源，作者不对因使用本软件造成的数据丢失或系统变更承担责任。

## 隐私

- 对话、知识库、记忆、日志默认全部存储在本机，没有遥测或账号系统
- 程序只会在以下情况联网：
  - 你使用「联网搜索 / 网页抓取」工具时请求对应网页
  - 你点击「一键安装 Ollama / 下载模型」时访问 Ollama 官网及模型仓库
  - 你在对话中明确要求 AI 打开网址时
- 本机 Ollama 服务默认监听 `127.0.0.1:11434`，不对外网开放

## 项目结构

```text
LocalAIAgent-release/
├─ local_ai_agent.py      # 主程序（单文件）
├─ app.ico                # 应用图标
├─ requirements.txt       # Python 依赖
├─ build.ps1              # PyInstaller 打包脚本
├─ CHANGELOG.md           # 更新记录
├─ SECURITY.md            # 安全问题反馈说明
├─ LICENSE                # MIT 许可证
└─ docs/
   └─ screenshots/        # README 使用的界面截图
```

## 从源码打包 exe

```powershell
pip install -r requirements.txt pyinstaller
.\build.ps1
```

输出为 `dist\LocalAIAgent.exe`。打包后的程序功能与发布版一致。

## 更新记录

见 [CHANGELOG.md](CHANGELOG.md)。

## 许可证

本项目使用 [MIT License](LICENSE)。

- Ollama 为 Ollama Inc. 的独立项目，遵循其自身许可证（MIT）
- 推荐下载的 Qwen、DeepSeek 等模型权重由各自作者发布，遵循各自的模型许可证，本项目不包含任何模型权重
- 第三方 Python 依赖（requests、pyautogui、Pillow、ddgs、pypdf、psutil、PyInstaller 等）遵循各自的开源许可证