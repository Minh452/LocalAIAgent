# -*- coding: utf-8 -*-
"""
本地 AI 电脑助手 (Local AI PC Agent)
====================================
基于 Ollama + Qwen 的桌面 Agent，可以直接操作这台 Windows 电脑。

功能
----
1. 对话：流式输出，实时显示 token、预填充与生成速度
2. 工具调用：多轮循环（可连续 截图 -> 识图 -> 点击），工具报错会自动要求模型修复
3. 本地操作：打开程序、截图、识图、鼠标、键盘、文件读写、列目录
4. 写代码：指定项目目录后新建/修改文件、精确替换、diff 预览确认、备份与撤销、
   gcc 语法检查、在 VS Code 里按行定位打开
5. 联网：DuckDuckGo 搜索 + 网页正文抓取
6. 安全：高危操作弹窗确认（含 diff 着色），可勾选「本会话不再询问」
7. 硬件：CPU / 内存 / GPU 占用与显存、温度实时采样
8. 统计：每轮 token 用量写入 CSV，右侧显示本次对话的 token 总量与上下文占用，可看明细
9. 上下文记忆：左侧实时显示「用户要什么 / 做了什么 / 还差什么」的自动摘要，
   历史太长时自动压缩早期对话，摘要写入 agent_memory.json，重启后仍生效
10. 自我修复：工具报错会自动要求模型继续修，不必你手动催

运行：python local_ai_agent.py
自检：local_ai_agent.exe --selftest
"""

import base64
import csv
import difflib
import glob as globmod
import html as htmlmod
import io
import json
import os
import platform
import queue
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import tkinter as tk
import traceback
import zipfile
from datetime import datetime

import requests

try:
    import psutil
except Exception:  # 没装也不影响主功能
    psutil = None

# ---------------------------------------------------------------- 基础配置

APP_NAME = "本地 AI 电脑助手"
APP_VERSION = "3.9.4"

_raw_host = os.environ.get("OLLAMA_HOST", "http://127.0.0.1:11434").strip()
if not _raw_host.startswith("http"):
    _raw_host = "http://" + _raw_host
OLLAMA_BASE = _raw_host.rstrip("/")

DEFAULT_CHAT_MODEL = "qwen2.5-coder:7b"
MAX_STEPS = 6            # 单轮对话最多工具调用轮次
HISTORY_LIMIT = 40       # 保留的历史消息条数（含工具结果）
CHART_POINTS = 40        # 曲线最多保留点数
# 这些工具只读信息，重复调用时可以直接用已有结果回答
INFO_TOOLS = {"web_search", "web_fetch", "read_text_file", "list_dir",
              "search_code", "system_info", "take_screenshot"}

SYSTEM_PROMPT = (
    "你是运行在用户 Windows 电脑上的本地 AI 助手，可以调用工具操作这台电脑、"
    "读取本地文件和联网搜索。规则：\n"
    "1. 需要获取屏幕、文件、网页的真实信息时，直接调用工具，不要凭空猜测。\n"
    "1.1 只要问题涉及实时或最新信息（天气、新闻、赛事、价格、版本、政策、人物近况、"
    "不确定的事实），必须先调用 web_search 再回答；你有联网搜索工具，"
    "绝对不要回答“我无法联网”或“我的知识截止到…”。需要细节就用 web_fetch 打开链接。\n"
    "2. 一次只做必要的操作，拿到工具结果后再决定下一步。\n"
    "3. 工具返回失败时，向用户说明失败原因，不要假装成功。\n"
    "4. 回答使用简体中文，简洁直接。\n"
    "5. 如果无法使用原生工具调用，就只输出一个 JSON 对象，"
    '格式为 {"name": 工具名, "arguments": {参数}}，不要再输出其它内容。\n'
    "6. 写或改 C/C++ 代码后，调用 compile_check 检查语法，报错就继续改到通过。\n"
    "7. 在 JSON 里传代码时，反斜杠必须写成双反斜杠："
    "C 里的 \\n 要写成 \\\\n，否则会被当成真的换行。\n"
    "8. 问硬件占用、CPU/GPU/内存情况时直接调用 system_info，不要截图。\n"
    "9. 看目录用 list_dir，读文件用 read_text_file，找代码用 search_code，"
    "不要用记事本之类的程序打开文件。\n"
    "10. 只做用户要求的事：让你写文件就用 create_file，不要顺手打开命令行、"
    "记事本或编辑器。\n"
    "11. 要在编辑器里看代码用 open_in_vscode，不要用命令行或模拟键盘启动。\n"
    "12. create_file 成功后直接用 compile_check 检查，文件已存在就改用 edit_file，"
    "不要反复创建同一个文件。\n"
    "13. 一个任务只写一次文件：工具返回成功后不要重发同一个调用，"
    "直接用一句话告诉用户结果。\n"
    "14. 联网搜索拿到结果后，直接用结果回答用户，不要再用同样关键词重复搜索。\n"
    "15. 用户说「打开某个网站/网页/搜索结果」时，用 open_url 在默认浏览器里打开；"
    "只是想了解内容就用 web_search + web_fetch，不要开浏览器。\n"
    "16. 用户让你启动桌面软件（微信、VS Code、浏览器等）时，先调用 list_local_apps "
    "看允许清单；在清单里就用 launch_app 启动。清单里没有就提示用户去 "
    "设置 → 本地软件调用 勾选，不要改用 open_program 绕过，也不要反复尝试。\n"
    "17. launch_app 只接受清单里的软件名，不要传 exe 路径；可选 target 参数把已经存在的"
    "文件或目录交给该软件打开（例如 VS Code 打开某个文件夹、WPS 打开某个 .docx）。\n"
    "18. 用户要「在 VS 里新建一个代码项目并写代码」时：先 create_project 建目录"
    "（自动生成 main.c、README.md、.vscode/tasks.json）并让 VS Code 打开它，"
    "紧接着必须自己调用 create_file 把用户要的代码写出来（路径只写文件名，"
    "如 sort.c）；不要回复“请你自己创建”，也不用再调 open_in_vscode。"
    "已有工程就 open_in_vscode 打开目录后直接写文件。\n"
    "19. 用户要「打开 WPS/Word 帮我新建一个文档并写内容」时用 new_document："
    "传 title、content 和 app（用户说 WPS 就传 WPS，说 Word 就传 Word）；"
    "content 用换行分段、可用 # 开头写小标题，字数要满足用户要求"
    "（要 200 字就写满 200 字，别只写一句）。不要用键盘模拟在软件里打字。\n"
    "20. new_document 和 create_project 不传路径时，程序会自动存到用户在"
    "「设置 → 偏好设置 → 生成产物保存地址」里指定的目录；你不需要自己猜盘符或拼路径。\n"
    "21. 文档要配图时：在 content 里单独一行写 ![说明](图片绝对路径)，"
    "或者把路径放进 images 参数（插到文末）。只用手上真实存在的图片路径"
    "（用户给的、截图工具返回的），不要编造路径。"
)

UI_FONT = "Microsoft YaHei UI"
MONO_FONT = "Consolas"

# ---------------------------------------------------------------- 中英文界面
UI_LANG = "zh"
_I18N_HOOKED = False

EN_TEXT = {
    # 品牌 / 通用
    "本地 AI 电脑助手": "Local AI Assistant",
    "本地 AI 电脑助手 v": "Local AI Assistant v",
    "设置": "Settings", "知识库": "Knowledge Base", "清空对话": "Clear Chat",
    "打开输出目录": "Open Output Folder", "导出对话": "Export Chat",
    "选择代码项目": "Choose Code Project", "自动批准工具": "Auto-approve tools",
    "允许执行命令": "Allow shell commands", "计划模式": "Plan mode",
    "运行": "Run", "用量": "Usage", "文件": "Files",
    "上下文 ▾": "Context ▾", "上下文": "Context", "标准": "Standard",
    "标准 ▾": "Standard ▾", "计划": "Plan", "自动执行": "Auto-run",
    "工具需确认，默认不允许执行命令": "Tools need confirmation; shell commands are off by default",
    "只输出步骤，不调用任何工具": "Output steps only; do not call any tools",
    "自动批准工具并允许执行命令": "Auto-approve tools and allow shell commands",
    "Enter 发送 · / 命令 · Esc 停止": "Enter to send · / for commands · Esc to stop",
    "0 步 · 生成 - t/s": "0 steps · gen - t/s",
    "0 tok · 上下文 -": "0 tok · context -",
    "输入你的任务，或输入 / 查看命令…": "Type a task, or / for commands…",
    "就绪": "Ready", "空": "Empty", "侧\n栏\n›": "S\ni\nd\ne\n›",
    "← 返回对话": "← Back to Chat", "选择": "Choose", "打开": "Open",
    "默认": "Default", "删除": "Delete", "关闭": "Close",
    "打开目录": "Open folder", "打开 CSV": "Open CSV",
    "保存修改": "Save changes", "保存修改 ●": "Save changes ●",
    "安装": "Install", "使用": "Use", "已安装": "Installed",
    "重新检测": "Detect again", "重新扫描": "Rescan", "清理缓存": "Clean Cache",
    "搜索": "Search", "取 消": "Cancel", "允许": "Allow", "拒绝": "Deny",
    "允 许": "Allow", "拒 绝": "Deny", "取消": "Cancel",
    # 左栏 / 记忆
    "上下文记忆": "Context Memory", "自动总结": "Auto-summarize",
    "+ 加要求": "+ Add requirement", "立即总结": "Summarize now",
    "清空记忆": "Clear memory", "工作区": "Workspace", "会话": "Chats",
    "记忆": "Memory", "＋ 新建对话": "＋ New Chat",
    "搜索会话": "Search chats", "右键会话：置顶 / 重命名 / 删除": "Right-click a chat: Pin / Rename / Delete",
    "还没有摘要。\n\n聊过几轮后会自动把早期对话压成记忆，也可以点「立即总结」。\n\n想加硬性要求就点「+ 加要求」，写「· 用户要求：…」，它会一直跟着这个对话，总结时也不会被覆盖。": "No summary yet.\n\nAfter a few turns, earlier messages are automatically compressed into memory, or click \"Summarize now\".\n\nTo add a hard requirement, click \"+ Add requirement\" and write \"· User requirement: ...\"; it stays with this chat and is not overwritten.",
    "暂无记忆": "No memory", "保存修改": "Save changes",
    # 顶部 / 输入区
    "硬件占用": "Hardware", "内存": "Memory", "采样中…": "Sampling…",
    "运行指标": "Run Metrics", "轮次": "Turns", "本轮合计": "Turn total",
    "本轮输入": "Turn input", "本轮输出": "Turn output",
    "平均每轮": "Avg / turn", "最近生成": "Last gen", "平均生成": "Avg gen",
    "最近耗时": "Last time", "用量明细": "Usage Details", "合计 -": "Total -",
    "时间": "Time", "模型": "Model", "输入": "Input", "输出": "Output",
    "生成": "Gen", "本次对话用量": "Chat Usage",
    "输入 - · 输出 - · 0 轮": "Input - · Output - · 0 turns",
    "上下文占用 -": "Context usage -", "最近一轮": "Last turn",
    "平均预填充": "Avg prefill", "本轮": "This turn",
    "右键聊天：复制 / 重生成 / 导出 · Ctrl+R 重生成": "Right-click chat: Copy / Regenerate / Export · Ctrl+R regenerate",
    "所有对话、知识库与文件均留在本机 · 由 Ollama 本地推理": "All chats, knowledge base and files stay on this PC · Local inference via Ollama",
    "Ollama：检测中…": "Ollama: checking…", "Ollama：": "Ollama: ",
    # 项目文件 / 上下文
    "项目文件": "Project Files", "选择项目目录后显示文件": "Choose a project folder to show files",
    "名称": "Name", "大小": "Size", "上下文用量": "Context Usage",
    "系统提示词": "System prompt", "工具定义": "Tool definitions",
    "对话消息": "Chat messages", "本次会话统计": "Session Stats",
    "会话统计": "Session Stats", "对话步数（模型调用）": "Steps (model calls)",
    "Token 合计": "Total tokens", "输入 / 输出": "Input / Output",
    "平均生成速度": "Avg generation speed", "平均预填充速度": "Avg prefill speed",
    # 设置页
    "识别本机配置与软件 → 推荐模型 / 授权软件": "Detect local hardware & apps → recommend models / authorize apps",
    "电脑配置": "PC Hardware", "处理器": "CPU", "核心 / 线程": "Cores / Threads",
    "内存": "RAM", "显卡": "GPU", "显存": "VRAM", "磁盘": "Disk", "系统": "OS",
    "选模型建议": "Model advice",
    "检测完配置后，这里会给出这台机器适合的模型档位。": "After detection, a suitable model tier for this PC will be shown here.",
    "适合本机的模型": "Recommended Models",
    "按显存留 15% 余量估算；点「安装」自动装好 Ollama 并下载模型": "Estimated with 15% VRAM headroom; click Install to set up Ollama and download the model",
    "一键安装 Ollama + 推荐模型": "One-click install Ollama + model",
    "本地软件调用": "Local App Access",
    "自动识别本机可调用的程序；只有勾选的才允许 AI 直接启动": "Detect installed apps; only checked apps may be launched by AI",
    "允许 AI 启动下面勾选的软件（总开关）": "Allow AI to launch checked apps (master switch)",
    "正在扫描本机软件…": "Scanning local apps…",
    "总开关关闭、或软件没勾选时，AI 的启动请求会被直接拒绝；新装了软件点「重新扫描」。": "If the master switch is off or an app is unchecked, launch requests are rejected. Click Rescan after installing new apps.",
    "偏好设置": "Preferences", "界面语言": "Language",
    "启动时自动启动 Ollama": "Start Ollama on launch",
    "显示思考过程与用时": "Show thinking process and time",
    "自动总结上下文记忆": "Auto-summarize context memory",
    "关闭软件时退出 Ollama": "Stop Ollama when closing the app",
    "生成产物保存地址": "Output folder", "对话记录保存地址": "Chat log folder",
    "清理本机缓存": "Clean Local Cache",
    "临时文件残留": "Temp file leftovers", "AI 截图缓存": "AI screenshot cache",
    "不会删除：会话、记忆、知识库、修改备份、对话记录，以及已生成的文档和代码项目。": "Keeps chats, memory, knowledge base, backups, chat logs, and generated documents/projects.",
    "没有可清理的缓存": "No cache to clean",
    "当前没有可清理的缓存。\n\n会话、记忆、知识库、修改备份和生成的文件不会动。": "No cache to clean.\n\nChats, memory, knowledge base, backups and generated files are untouched.",
    "新建文档直接存这里；AI 建的项目放它的 projects 子目录。": "New documents are saved here; AI projects go in its projects subfolder.",
    "留空＝默认：文档存当前项目目录（没有就桌面），项目存 D:\\mycode。": "Empty = default: documents go to the current project folder (or Desktop), projects to D:\\mycode.",
    "每轮对话自动追加到这里的 .md 文件，可直接编辑或删除。": "Each turn is appended to a .md file here; edit or delete it freely.",
    "还没设置产物目录，先点「选择」": "No output folder set; click Choose first",
    "记录目录不可用": "Chat log folder unavailable",
    # 知识库
    "加资料 → 自动切片建索引 → 回答时引用并注明出处": "Add docs → auto chunk & index → cite sources in answers",
    "添加文件": "Add Files", "添加文件夹": "Add Folder", "重建索引": "Rebuild Index",
    "已加入的文档": "Indexed Documents", "支持 txt / md / docx / pdf / csv / json 和常见代码文件": "Supports txt / md / docx / pdf / csv / json and common code files",
    "怎么用": "How it works", "资料只存在本机；检索不到就不硬编": "Files stay on this PC; no guessing when retrieval finds nothing",
    "回答问题时参考知识库": "Use knowledge base when answering",
    "打开知识库目录": "Open KB folder",
    "知识库是空的。\n加进来的文档会切片、建索引，回答时自动挑最相关的几段给模型。": "Knowledge base is empty.\nAdded documents are chunked and indexed; relevant passages are given to the model when answering.",
    "1. 右上「添加文件」选 docx / pdf / txt / md，或「添加文件夹」整批加": "1. Click \"Add Files\" for docx / pdf / txt / md, or \"Add Folder\" for a batch",
    "2. 装了 nomic-embed-text 就自动建向量索引（语义检索）；没有就用关键词匹配": "2. With nomic-embed-text installed, a vector index (semantic search) is used; otherwise keyword matching",
    "3. 提问时程序取最相关的 %d 段（最多 %d 字）拼进提示词，并在回答里标（文件名）": "3. At question time, the top %d chunks (up to %d chars) are added to the prompt and cited as (filename)",
    "4. 大文件第一次索引要等十几秒到几分钟，状态栏会显示进度": "4. The first index of a large file may take from seconds to minutes; progress is shown in the status bar",
    "5. 换了资料或改了文件，点「重建索引」；删文件直接点行尾「删除」": "5. After changing files, click \"Rebuild Index\"; delete a file with \"Delete\" at the end of its row",
    "回答时会参考知识库": "Knowledge base is used for answers",
    "已关闭：回答不再检索知识库": "Off: answers no longer search the knowledge base",
    "还没有资料。点右上「添加文件」或「添加文件夹」。": "No documents yet. Click \"Add Files\" or \"Add Folder\" at top right.",
    "知识库": "Knowledge Base", "向量": "Vector", "关键词": "Keyword",
    "选择要加入知识库的文件": "Choose files to add to the knowledge base",
    "支持的文档": "Supported documents", "所有文件": "All files",
    "选择文件夹（会递归加入支持的文档）": "Choose a folder (supported documents added recursively)",
    "这些路径里没有支持的文件（txt / md / docx / pdf / 代码）": "No supported files in these paths (txt / md / docx / pdf / code)",
    "没有可重建的文件": "No files to rebuild",
    # 对话 / 菜单
    "新对话已就绪\n": "New chat is ready\n",
    "直接输入任务开始，或输入 / 查看斜杠命令；\n左侧可切换会话 / 编辑记忆，右侧可看用量与项目文件。\n": "Type a task to begin, or / to view slash commands;\nswitch chats / edit memory on the left, view usage and project files on the right.\n",
    "斜杠命令\n": "Slash Commands\n", "助手\n": "Assistant\n", "你\n": "You\n",
    "复制选中": "Copy selection", "复制最后一条回答": "Copy last answer",
    "重新生成上一条": "Regenerate last answer", "导出对话为 Markdown": "Export chat as Markdown",
    "全选": "Select all", "复制": "Copy", "重新生成": "Regenerate", "导出": "Export",
    "删除对话": "Delete Chat", "删除对话项目": "Delete Chat Project",
    "重命名对话项目": "Rename Chat Project", "新的名字：": "New name:",
    "置顶": "Pin", "取消置顶": "Unpin", "未命名": "Untitled",
    "默认对话": "Default Chat", "未命名对话": "Untitled Chat",
    "帮我打开 VS，新建一个 sort_demo 项目，写个冒泡排序并加注释": "Open VS Code, create a sort_demo project and write bubble sort with comments",
    "打开 WPS，帮我写一份 300 字的自我介绍文档": "Open WPS and write a 300-word personal introduction document",
    "在项目里新建 hello.c，写一个冒泡排序并加注释": "Create hello.c in the project with bubble sort and comments",
    "把 main.c 里的 printf 改成 puts": "Replace printf with puts in main.c",
    "帮我截个屏，看看屏幕上有什么": "Take a screenshot and tell me what is on screen",
    "先点上方「选择代码项目」定好目录，再输入指令。例如：\n  · 帮我打开 VS，新建一个 sort_demo 项目，写个冒泡排序并加注释\n  · 打开 WPS，帮我写一份 300 字的自我介绍文档\n  · 在项目里新建 hello.c，写一个冒泡排序并加注释\n  · 把 main.c 里的 printf 改成 puts\n  · 帮我截个屏，看看屏幕上有什么\n左侧「工作区」切换会话 / 编辑记忆，右键会话可置顶、重命名、删除。\n输入 / 可弹出斜杠命令（/help 查看全部）；点上下文进度环看 token 构成。\n右侧「运行 / 用量 / 文件」页签可看硬件、Token 用量和项目文件树。\n右键对话区可复制 / 重新生成 / 导出对话；Ctrl+R 直接重生成。\n选择「计划」模式后它只给方案不动手；改文件前会弹出 diff 让你确认。\n": "First click \"Choose Code Project\" above to set a folder, then enter a task. Examples:\n  · Open VS Code and create a sort_demo project with bubble sort and comments\n  · Open WPS and write a 300-word personal introduction\n  · Create hello.c in the project with bubble sort and comments\n  · Replace printf with puts in main.c\n  · Take a screenshot and tell me what is on screen\nUse \"Workspace\" on the left to switch chats / edit memory; right-click a chat to pin, rename or delete it.\nType / for slash commands (/help lists all); click the context ring to see token usage.\nUse the \"Run / Usage / Files\" tabs on the right for hardware, token usage and project files.\nRight-click the chat to copy / regenerate / export; Ctrl+R regenerates.\nPlan mode only gives steps without acting; editing files opens a diff for confirmation.\n",
    # 提示 / 状态
    "设置已保存": "Settings saved", "已连接": "Connected", "已安装": "Installed",
    "正在扫描本机软件…": "Scanning local apps…", "推荐模型均已安装": "All recommended models are installed",
    "推荐模型": "Recommended model", "下载推荐模型：%s": "Download recommended model: %s",
    "一键安装 Ollama + %s": "One-click install Ollama + %s",
    "推荐模型都已经安装好了": "All recommended models are already installed",
    "正在安装 %s…": "Installing %s…", "准备安装 %s…": "Preparing to install %s…",
    "正在下载 Ollama 安装包（约 2 GB）…": "Downloading Ollama installer (~2 GB)…",
    "正在启动 Ollama…": "Starting Ollama…", "正在下载模型 %s…": "Downloading model %s…",
    "正在确认模型列表…": "Checking model list…", "准备中": "Preparing",
    "未知错误": "Unknown error", "安装失败": "Install failed",
    "已清理缓存 %s": "Cache cleaned: %s", "上下文…": "Context…",
    "收起 / 展开左侧记忆栏。": "Collapse / expand the left memory panel.",
    "还没有摘要。": "No summary yet.",
    "项目：未选择（相对路径按程序目录解析）": "Project: none (relative paths resolve against the app folder)",
    "Ollama：启动中…": "Ollama: starting…", "正在检查本地 Ollama…": "Checking local Ollama…",
    "Ollama 未启动": "Ollama not running",
    "正在扫描本机软件（注册表 + 常见安装目录）…": "Scanning local apps (registry + common install folders)…",
    "正在读取 CPU / 显卡信息…": "Reading CPU / GPU information…",
    "思考中": "Thinking",
    "轻量代码模型，老机器/核显也能跑": "Lightweight coding model; runs on older PCs and integrated graphics",
    "代码与日常任务最均衡，默认推荐；上下文拉 16k/32k 直接改 num_ctx 就行，不用另装变体": "Best all-round coding & daily model (default); for 16k/32k context just change num_ctx, no extra variant needed",
    "9B，支持思考过程、识图和原生工具调用": "9B; supports reasoning, image understanding and native tool calls",
    "中文推理带思考链，回答偏慢": "Chinese reasoning model with chain-of-thought; slower responses",
    "14B，需要 10GB 以上显存": "14B; needs 10GB+ VRAM",
    "32B，需要 24GB 显存，笔记本基本跑不动": "32B; needs 24GB VRAM, too heavy for most laptops",
    "快速": "Fast", "均衡": "Balanced", "强推理": "Reasoning", "大模型": "Large",
    "  已安装": "  Installed", "未检测到 NVIDIA 独立显卡": "No NVIDIA GPU detected",
    "先点右上角「重新检测」读取配置": 'Click "Detect again" at top right to read hardware',
    "正在安装模型…": "Installing model…",
    "没扫描到可调用软件，点「重新扫描」": 'No launchable apps found; click "Rescan"',
    "（总开关关闭，AI 目前不能启动任何软件）": " (master switch off; AI cannot launch any app)",
    "（AI 只能启动勾选的这些）": " (AI can only launch checked apps)",
}


def tr(text):
    """按当前界面语言翻译界面文案；找不到译文时原样返回。"""
    if UI_LANG != "en" or not isinstance(text, str):
        return text
    if text in EN_TEXT:
        return EN_TEXT[text]
    # 常用动态文案
    rules = (
        (r"^Ollama：(.+)$", lambda m: "Ollama: " + tr(m.group(1))),
        (r"^上下文：(.+)$", lambda m: "Context: " + m.group(1)),
        (r"^上下文 (.+) ▾$", lambda m: "Context " + m.group(1) + " ▾"),
        (r"^(.+) 上下文$", lambda m: m.group(1) + " context"),
        (r"^项目：(.+)$", lambda m: "Project: " + m.group(1)),
        (r"^对话 (\d+)$", lambda m: "Chat " + m.group(1)),
        (r"^对话项目「(.+)」· 已恢复 (\d+) 条记录\n$", lambda m: 'Chat project "%s" · restored %s messages\n' % (m.group(1), m.group(2))),
        (r"^已重命名为「(.+)」$", lambda m: 'Renamed to "%s"' % m.group(1)),
        (r"^已删除对话「(.+)」$", lambda m: 'Deleted chat "%s"' % m.group(1)),
        (r"^已切换到「(.+)」$", lambda m: 'Switched to "%s"' % m.group(1)),
        (r"^已新建对话项目「(.+)」$", lambda m: 'Created chat project "%s"' % m.group(1)),
        (r"^已移除：(.+)$", lambda m: "Removed: " + m.group(1)),
        (r"^已打开：(.+)$", lambda m: "Opened: " + m.group(1)),
        (r"^打开失败：(.+)$", lambda m: "Failed to open: " + m.group(1)),
        (r"^正在索引 (\d+)/(\d+)：(.+)$", lambda m: "Indexing %s/%s: %s" % (m.group(1), m.group(2), m.group(3))),
        (r"^准备索引 (\d+) 个文件…$", lambda m: "Preparing to index %s files…" % m.group(1)),
        (r"^完成：(\d+)/(\d+) 个文件已入库$", lambda m: "Done: %s/%s files indexed" % (m.group(1), m.group(2))),
        (r"^已清理 (\d+) 项，释放 (.+)；(\d+) 项正在被占用已跳过（(.+)）。$", lambda m: "Cleaned %s items, freed %s; skipped %s in-use items (%s)." % m.groups()),
        (r"^已清理 (\d+) 项缓存，释放 (.+)。\n.*$", lambda m: "Cleaned %s cache items, freed %s.\nChats, memory, KB, backups and outputs were untouched." % m.groups()),
        (r"^(\d+) 项$", lambda m: m.group(1) + " items"),
        (r"^(\d+) 个文件 · (\d+) 个片段 · (.+)检索 · 索引 (.+)$", lambda m: "%s files · %s chunks · %s retrieval · index %s" % m.groups()),
        (r"^(\d+) 片段 · (.+) · (.+)$", lambda m: "%s chunks · %s · %s" % m.groups()),
        (r"^(.+)不可用：(.+)$", lambda m: "%s unavailable: %s" % (m.group(1), m.group(2))),
        (r"^输入 (.+) · 输出 (.+) · (\d+) 轮$", lambda m: "Input %s · Output %s · %s turns" % m.groups()),
        (r"^本次 (\d+) 轮 · (.+)$", lambda m: "This chat: %s turns · %s" % (m.group(1), m.group(2))),
        (r"^(\d+(?:\.\d+)?) tok · 上下文 (.+)$", lambda m: "%s tok · context %s" % (m.group(1), m.group(2))),
        (r"^(\d+(?:\.\d+)?) tok · 上下文 -$", lambda m: "%s tok · context -" % m.group(1)),
        (r"^上下文 (.+)$", lambda m: "Context " + m.group(1)),
        (r"^目录：(.+)$", lambda m: "Folder: " + m.group(1)),
        (r"^留空＝默认存 (.+)（一个对话项目一个 \.md，可手动删除）。$", lambda m: "Empty = default folder: %s (one .md per chat, safe to delete)." % m.group(1)),
        (r"^3\. 提问时程序取最相关的 (\d+) 段（最多 (\d+) 字）拼进提示词，并在回答里标（文件名）$", lambda m: "3. At question time, the top %s chunks (up to %s chars) are added to the prompt and cited as (filename)" % (m.group(1), m.group(2))),
        (r"^(.+) (\d+)轮 · (.+)$", lambda m: "%s · %s turns · %s" % (m.group(1), m.group(2), m.group(3))),
        (r"^(.+) 等$", lambda m: m.group(1) + " etc."),
        (r"^(.+) 上下文$", lambda m: m.group(1) + " context"),
        (r"^欢迎使用 (.+)\n$", lambda m: "Welcome to %s\n" % tr(m.group(1))),
        (r"^(\d+) 核 / (\d+) 线程$", lambda m: "%s cores / %s threads" % m.groups()),
        (r"^(.+) · 驱动 (.+)$", lambda m: "%s · driver %s" % m.groups()),
        (r"^(.*?) (\d+) GB 可用 / (\d+) GB 总容量$", lambda m: "%s %s GB free / %s GB total" % m.groups()),
        (r"^检测完成 · (.+)$", lambda m: "Detection complete · " + m.group(1)),
        (r"^(\d+) GB 显存：14B 量化模型也能跑，长上下文更稳；同时开多个模型会互相抢显存。$", lambda m: "%s GB VRAM: 14B quantized models fit, long context is safer; avoid running multiple models at once." % m.group(1)),
        (r"^(\d+) GB 显存：7B / 9B 量化模型最稳（推荐 qwen2\.5-coder:7b、qwen3\.5:9b）；14B 会溢出到内存，明显变慢。$", lambda m: "%s GB VRAM: 7B / 9B quantized models are the sweet spot (qwen2.5-coder:7b, qwen3.5:9b); 14B spills to RAM and slows down." % m.group(1)),
        (r"^(\d+) GB 显存：建议 3B~7B 量化模型；上下文别开太大，否则会挤占显存。$", lambda m: "%s GB VRAM: 3B~7B quantized models recommended; keep context moderate to save VRAM." % m.group(1)),
        (r"^没检测到独立显卡（内存 (\d+) GB）：建议 3B 以内的小模型，或直接用云端模型。$", lambda m: "No discrete GPU (RAM %s GB): use a small model up to 3B, or a cloud model." % m.group(1)),
        (r"^按 (.+) GB (显存|可用内存) 估算，一次只跑一个模型；点「安装」自动下载。$", lambda m: "Estimated for %s GB %s; one model at a time; click Install to download." % (m.group(1), "VRAM" if m.group(2) == "显存" else "available RAM")),
        (r"^识别到 (\d+) 个可调用软件 · 已勾选 (\d+) 个$", lambda m: "%s launchable apps found · %s checked" % m.groups()),
    )
    for pat, fn in rules:
        m = re.match(pat, text)
        if m:
            return fn(m)
    return text


def _tr_string(value):
    try:
        return tr(value) if isinstance(value, str) else value
    except Exception:
        return value


def _install_i18n_hooks():
    """运行时把 Tk 控件上的中文文案统一走 tr()，切换语言后重建界面即可。"""
    global _I18N_HOOKED
    if _I18N_HOOKED:
        return
    _I18N_HOOKED = True

    def wrap_widget(cls, attrs=("text",)):
        orig = cls.__init__

        def init(self, *args, **kwargs):
            for a in attrs:
                if a in kwargs:
                    kwargs[a] = _tr_string(kwargs[a])
            return orig(self, *args, **kwargs)
        cls.__init__ = init

    for cls in (tk.Label, tk.Button, tk.Menubutton, tk.Checkbutton,
                tk.Radiobutton, tk.Message):
        try:
            wrap_widget(cls)
        except Exception:
            pass
    try:
        wrap_widget(tk.Wm, attrs=("title",))
    except Exception:
        pass

    try:
        orig_sv_init = tk.StringVar.__init__

        def sv_init(self, *args, **kwargs):
            if "value" in kwargs:
                kwargs["value"] = _tr_string(kwargs["value"])
            elif len(args) >= 2:
                args = list(args)
                args[1] = _tr_string(args[1])
            return orig_sv_init(self, *args, **kwargs)
        tk.StringVar.__init__ = sv_init

        orig_set = tk.StringVar.set

        def sv_set(self, value):
            return orig_set(self, _tr_string(value))
        tk.StringVar.set = sv_set
    except Exception:
        pass

    # 运行中 configure(text=...) / title(...) 也要翻译
    try:
        def wrap_configure(orig):
            def fn(self, *args, **kwargs):
                if "text" in kwargs:
                    kwargs["text"] = _tr_string(kwargs["text"])
                return orig(self, *args, **kwargs)
            return fn

        _orig_cfg = tk.Misc.configure
        tk.Misc.configure = wrap_configure(_orig_cfg)
        tk.Misc.config = tk.Misc.configure

        _orig_title = tk.Wm.title

        def wm_title(self, string=None):
            if string is not None:
                string = _tr_string(string)
            return _orig_title(self, string)
        tk.Wm.title = wm_title
    except Exception:
        pass

    try:
        from tkinter import ttk as _ttk
        for cls in (_ttk.Button, _ttk.Label, _ttk.Checkbutton,
                    _ttk.Radiobutton, _ttk.Menubutton):
            wrap_widget(cls)
        if hasattr(_ttk, "Widget"):
            _orig_ttk_cfg = _ttk.Widget.configure
            _orig_tk_cfg = tk.Misc.configure

            def ttk_configure(self, *args, **kwargs):
                if "text" in kwargs:
                    kwargs["text"] = _tr_string(kwargs["text"])
                return _orig_ttk_cfg(self, *args, **kwargs)
            _ttk.Widget.configure = ttk_configure
            _ttk.Widget.config = ttk_configure
    except Exception:
        pass

    try:
        orig_add_command = tk.Menu.add_command
        orig_add_cascade = tk.Menu.add_cascade
        orig_add_check = tk.Menu.add_checkbutton
        orig_add_radio = tk.Menu.add_radiobutton

        def menu_wrap(orig):
            def fn(self, *args, **kwargs):
                if "label" in kwargs:
                    kwargs["label"] = _tr_string(kwargs["label"])
                return orig(self, *args, **kwargs)
            return fn
        tk.Menu.add_command = menu_wrap(orig_add_command)
        tk.Menu.add_cascade = menu_wrap(orig_add_cascade)
        tk.Menu.add_checkbutton = menu_wrap(orig_add_check)
        tk.Menu.add_radiobutton = menu_wrap(orig_add_radio)
    except Exception:
        pass

    try:
        from tkinter import messagebox as _mb
        for name in ("showinfo", "showwarning", "showerror", "askyesno",
                     "askokcancel", "askquestion"):
            orig = getattr(_mb, name)

            def mb_wrap(orig=orig):
                def fn(*args, **kwargs):
                    args = list(args)
                    if len(args) >= 1:
                        args[0] = _tr_string(args[0])
                    if len(args) >= 2:
                        args[1] = _tr_string(args[1])
                    if "title" in kwargs:
                        kwargs["title"] = _tr_string(kwargs["title"])
                    if "message" in kwargs:
                        kwargs["message"] = _tr_string(kwargs["message"])
                    return orig(*args, **kwargs)
                return fn
            setattr(_mb, name, mb_wrap())
    except Exception:
        pass

    try:
        from tkinter import simpledialog as _sd
        orig = _sd.askstring

        def askstring(*args, **kwargs):
            args = list(args)
            if len(args) >= 1:
                args[0] = _tr_string(args[0])
            if len(args) >= 2:
                args[1] = _tr_string(args[1])
            if "title" in kwargs:
                kwargs["title"] = _tr_string(kwargs["title"])
            if "prompt" in kwargs:
                kwargs["prompt"] = _tr_string(kwargs["prompt"])
            return orig(*args, **kwargs)
        _sd.askstring = askstring
    except Exception:
        pass

    try:
        from tkinter import filedialog as _fd
        for name in ("askopenfilenames", "askopenfilename", "askdirectory",
                     "asksaveasfilename"):
            if hasattr(_fd, name):
                orig = getattr(_fd, name)

                def fd_wrap(orig=orig):
                    def fn(*args, **kwargs):
                        if "title" in kwargs:
                            kwargs["title"] = _tr_string(kwargs["title"])
                        return orig(*args, **kwargs)
                    return fn
                setattr(_fd, name, fd_wrap())
    except Exception:
        pass


def get_system_prompt():
    if UI_LANG == "en":
        return SYSTEM_PROMPT.replace(
            "4. 回答使用简体中文，简洁直接。",
            "4. Always answer in English, concisely and directly.")
    return SYSTEM_PROMPT


def base_dir():
    """exe 或脚本所在目录，日志、截图都放这里。"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


BASE_DIR = base_dir()
LOG_FILE = os.path.join(BASE_DIR, "agent_log.csv")
SHOT_DIR = os.path.join(BASE_DIR, "screenshots")
BACKUP_DIR = os.path.join(BASE_DIR, "backups")
CONFIG_FILE = os.path.join(BASE_DIR, "agent_config.json")
MEMORY_FILE = os.path.join(BASE_DIR, "agent_memory.json")
SESSIONS_DIR = os.path.join(BASE_DIR, "sessions")   # 每个"对话项目"一个 json


# ---------------------------------------------------------------- 缓存清理

def _path_size(path):
    total = 0
    try:
        if os.path.isfile(path):
            return os.path.getsize(path)
        for root, _dirs, files in os.walk(path):
            for fn in files:
                try:
                    total += os.path.getsize(os.path.join(root, fn))
                except OSError:
                    pass
    except OSError:
        pass
    return total


def scan_cache(temp_root=None, shot_dir=None, active_mei=None):
    """统计可清理的缓存：残留的 exe 临时解压目录 + AI 截图。

    只扫描不删除；当前正在运行的 exe 解压目录会被排除，避免误删自身。
    会话、记忆、知识库、修改备份、对话记录与任务产物都不在清理范围内。
    """
    t_root = temp_root or tempfile.gettempdir()
    s_dir = SHOT_DIR if shot_dir is None else shot_dir
    if active_mei is None:
        active_mei = getattr(sys, "_MEIPASS", "") if getattr(
            sys, "frozen", False) else ""
    active = ""
    if active_mei:
        try:
            active = os.path.normcase(os.path.realpath(active_mei))
        except OSError:
            active = ""
    meis = []
    try:
        with os.scandir(t_root) as it:
            for entry in it:
                try:
                    if not entry.name.upper().startswith("_MEI"):
                        continue
                    if not entry.is_dir():
                        continue
                    full = os.path.realpath(entry.path)
                    if active and os.path.normcase(full) == active:
                        continue
                    meis.append({"path": full, "name": entry.name,
                                 "size": _path_size(full)})
                except OSError:
                    continue
    except OSError:
        pass
    for fn in ("LocalAIAgent_OllamaSetup.exe",
               "LocalAIAgent_OllamaSetup.exe.part"):
        full = os.path.join(t_root, fn)
        if os.path.isfile(full):
            try:
                size = os.path.getsize(full)
            except OSError:
                size = 0
            meis.append({"path": os.path.realpath(full), "name": fn,
                         "size": size})
    shots = []
    try:
        for fn in os.listdir(s_dir):
            low = fn.lower()
            if not (low.startswith("shot_") and low.endswith(".png")):
                continue
            full = os.path.join(s_dir, fn)
            if not os.path.isfile(full):
                continue
            try:
                size = os.path.getsize(full)
            except OSError:
                size = 0
            shots.append({"path": full, "name": fn, "size": size})
    except OSError:
        pass
    mei_bytes = sum(x["size"] for x in meis)
    shot_bytes = sum(x["size"] for x in shots)
    return {"mei": meis, "shots": shots, "mei_bytes": mei_bytes,
            "shot_bytes": shot_bytes, "total_bytes": mei_bytes + shot_bytes}


def _rm_path(path):
    """删除文件或目录，先去掉只读属性；失败返回 False 不抛异常。"""
    try:
        if os.path.isdir(path) and not os.path.islink(path):
            for root, dirs, files in os.walk(path):
                for name in files:
                    try:
                        os.chmod(os.path.join(root, name), 0o666)
                    except OSError:
                        pass
                for name in dirs:
                    try:
                        os.chmod(os.path.join(root, name), 0o777)
                    except OSError:
                        pass
            shutil.rmtree(path)
        else:
            os.remove(path)
        return True
    except OSError:
        return False
    except Exception:
        return False


def clean_cache(info=None):
    """按 scan_cache 的结果执行清理，返回释放字节数、成功/失败数量。"""
    info = info or scan_cache()
    freed = 0
    removed = 0
    failed = []
    for item in list(info.get("mei") or []) + list(info.get("shots") or []):
        path = item.get("path")
        if not path:
            continue
        if _rm_path(path):
            freed += int(item.get("size") or 0)
            removed += 1
        else:
            failed.append(item.get("name") or path)
    return {"freed_bytes": freed, "removed": removed, "failed": failed}


# 打包成 --windowed 的 exe 后，任何 subprocess 默认都会弹一个黑色控制台窗口，
# 每隔两秒采样一次 GPU 就会变成"一直闪"。统一加 CREATE_NO_WINDOW 掐掉。
NO_WINDOW = 0x08000000 if os.name == "nt" else 0

SUMMARY_PROMPT = (
    "你是本地 AI 助手的记忆整理器。把收到的对话压成一份工作记忆，"
    "固定四行，每行以「· 」开头，不要开场白、不要寒暄：\n"
    "· 目标：（用户这次想做成什么，一句话）\n"
    "· 已完成：（做完的事、写过或改过的文件名）\n"
    "· 关键决定：（约定好的做法、路径、模型、限制）\n"
    "· 下一步：（还没做完、接下来该做什么；没有就写「暂无」）\n"
    "每行不超过 45 字，总长不超过 180 字；没有内容写「暂无」。"
    "【已有记忆】里以「· 用户要求」开头的行是用户亲自写的硬性要求，"
    "必须原样保留在结果最后，一个字都不要改。"
    "新任务取代旧任务时以新任务为准，同一件事不要重复。"
)

COMPRESS_TRIGGER = 16   # 历史消息超过这个条数就自动压缩一次
COMPRESS_KEEP = 6       # 压缩后保留最近几条原文

PROJECT_DIR = ""      # 当前代码项目目录，可在界面里切换
OUTPUT_DIR = ""       # 生成产物保存目录，设置 → 偏好设置 里指定
CHATLOG_DIR = ""      # 对话记录保存目录，留空＝程序目录\chats
NUM_CTX_PREF = 0      # 上下文上限：0＝按显存自动，其它＝固定 token 数
CTX_CHOICES = [("自动（按显存）", 0), ("4k", 4096), ("8k", 8192),
               ("16k", 16384), ("32k", 32768)]
MONITOR = None        # 硬件采样器，运行时注入
_VRAM_GB = None


def vram_gb():
    """显卡显存（GB），查一次就缓存；查不到返回 0。"""
    global _VRAM_GB
    if _VRAM_GB is not None:
        return _VRAM_GB
    try:
        exe = shutil.which("nvidia-smi") or r"C:\Windows\System32\nvidia-smi.exe"
        out = subprocess.run(
            [exe, "--query-gpu=memory.total", "--format=csv,noheader,nounits"],
            capture_output=True, text=True, timeout=6,
            creationflags=NO_WINDOW).stdout
        vals = [float(x) for x in re.findall(r"\d+(?:\.\d+)?", out or "")]
        _VRAM_GB = (max(vals) / 1024.0) if vals else 0.0
    except Exception:
        _VRAM_GB = 0.0
    return _VRAM_GB


def auto_num_ctx(model_max=None, model_size=None):
    """按显存和模型体积定上下文：给大了 KV 缓存会溢出到内存，
    GPU 占用低、生成明显变慢（8 GB 卡跑 9B 时最明显）。
    用户在设置里手动指定了上限时，以用户为准。"""
    v = vram_gb()
    if NUM_CTX_PREF:
        cap = int(NUM_CTX_PREF)
    elif v <= 0:
        cap = 8192
    elif v >= 16:
        cap = 32768
    elif v >= 12:
        cap = 16384
    elif v >= 6:
        if model_size:
            cap = 8192 if model_size <= v * 0.62 else 4096
        else:
            cap = 8192 if v >= 8 else 4096
    else:
        cap = 4096
    if model_max:
        cap = min(cap, int(model_max))
    return cap


def ctx_choices():
    return [label for label, _v in CTX_CHOICES]


def ctx_label(value):
    for label, v in CTX_CHOICES:
        if int(v) == int(value or 0):
            return label
    return ctx_choices()[0]


def load_config():
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_config(data):
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


# ---------------------------------------------------------------- 启动 / 配置检测

def ollama_alive(timeout=2):
    try:
        r = requests.get(OLLAMA_BASE + "/api/tags", timeout=timeout)
        return r.status_code == 200
    except Exception:
        return False


def stop_ollama(timeout=8):
    """关软件时把 Ollama 一起退掉（托盘进程 + 后台 serve + 子进程）。"""
    killed = []
    for name in ("ollama app.exe", "ollama.exe"):
        try:
            r = subprocess.run(["taskkill", "/IM", name, "/T", "/F"],
                               creationflags=NO_WINDOW,
                               stdout=subprocess.DEVNULL,
                               stderr=subprocess.DEVNULL, timeout=timeout)
            if r.returncode == 0:
                killed.append(name)
        except Exception:
            pass
    t0 = time.time()
    while time.time() - t0 < timeout:
        if not ollama_alive(timeout=0.6):
            break
        time.sleep(0.3)
    return killed


# ---------------------------------------------------------------- 本地知识库

KB_ENABLED = True          # 回答时是否检索知识库
KB_DIR = ""                # 空＝BASE_DIR\knowledge
KB_TOP_K = 4
KB_MAX_CHARS = 2600        # 注进提示词的上限，别把上下文吃光
KB_CHUNK = 700
KB_OVERLAP = 100
KB_TEXT_EXT = {".txt", ".md", ".markdown", ".csv", ".json", ".log", ".ini",
               ".cfg", ".yaml", ".yml", ".py", ".c", ".h", ".cpp", ".cc",
               ".hpp", ".java", ".js", ".ts", ".html", ".css", ".xml",
               ".sql", ".bat", ".ps1", ".sh"}
KB_SUPPORTED_EXT = KB_TEXT_EXT | {".docx", ".pdf"}
_KB_CACHE = {"version": 1, "embed_model": "", "files": [], "chunks": []}
_KB_LOADED = False


def kb_root():
    d = str(KB_DIR or "").strip() or os.path.join(BASE_DIR, "knowledge")
    try:
        os.makedirs(d, exist_ok=True)
    except Exception:
        pass
    return d


def kb_index_path():
    return os.path.join(kb_root(), "kb_index.json")


def kb_load(force=False):
    global _KB_CACHE, _KB_LOADED
    if _KB_LOADED and not force:
        return _KB_CACHE
    _KB_LOADED = True
    try:
        with open(kb_index_path(), encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict) and isinstance(data.get("chunks"), list):
            _KB_CACHE = data
    except Exception:
        _KB_CACHE = {"version": 1, "embed_model": "", "files": [], "chunks": []}
    return _KB_CACHE


def kb_save():
    try:
        tmp = kb_index_path() + ".tmp"
        with open(tmp, "w", encoding="utf-8", newline="") as f:
            json.dump(_KB_CACHE, f, ensure_ascii=False, separators=(",", ":"))
        os.replace(tmp, kb_index_path())
    except Exception:
        pass


def _read_plain_text(path):
    for enc in ("utf-8-sig", "utf-8", "gbk", "gb18030"):
        try:
            with open(path, encoding=enc) as f:
                return f.read()
        except UnicodeDecodeError:
            continue
        except Exception:
            break
    try:
        with open(path, encoding="utf-8", errors="ignore") as f:
            return f.read()
    except Exception:
        return ""


def _docx_text(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8", "ignore")
    xml = re.sub(r"</w:p>", "\n", xml)
    xml = re.sub(r"<w:tab[^>]*/>", "\t", xml)
    xml = re.sub(r"<w:br[^>]*/>", "\n", xml)
    txt = re.sub(r"<[^>]+>", "", xml)
    return htmlmod.unescape(txt)


def _pdf_text(path):
    try:
        import pypdf
    except Exception:
        return "", "缺少 pypdf，读不了 PDF（可先另存为 docx）"
    try:
        reader = pypdf.PdfReader(path)
        out = []
        for page in reader.pages[:400]:
            try:
                out.append(page.extract_text() or "")
            except Exception:
                pass
        return "\n".join(out), ""
    except Exception as exc:
        return "", "PDF 解析失败：%s" % exc


def extract_doc_text(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        try:
            return _docx_text(path), ""
        except Exception as exc:
            return "", "docx 解析失败：%s" % exc
    if ext == ".pdf":
        return _pdf_text(path)
    if ext in KB_TEXT_EXT:
        return _read_plain_text(path), ""
    return "", "不支持的文件类型 %s" % (ext or "（无扩展名）")


def chunk_text(text, size=KB_CHUNK, overlap=KB_OVERLAP):
    text = (text or "").replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+\n", "\n", text)
    text = re.sub(r"\n{3,}", "\n\n", text).strip()
    if not text:
        return []
    chunks, i, n = [], 0, len(text)
    while i < n:
        end = min(n, i + size)
        if end < n:
            cut = text.rfind("\n", i + size // 2, end)
            if cut > i:
                end = cut
        piece = text[i:end].strip()
        if piece:
            chunks.append(piece)
        if end >= n:
            break
        i = max(end - overlap, i + 1)
    return chunks


def kb_embed_model_name():
    try:
        r = requests.get(OLLAMA_BASE + "/api/tags", timeout=5)
        names = [m.get("name", "") for m in r.json().get("models", [])]
    except Exception:
        names = []
    cands = [n for n in names if "embed" in n.lower()]
    if not cands:
        return ""
    for n in cands:
        if "latest" in n:
            return n
    return cands[0]


def kb_embed(text, model):
    r = requests.post(OLLAMA_BASE + "/api/embeddings",
                      json={"model": model, "prompt": text,
                            "keep_alive": "30m"}, timeout=120)
    r.raise_for_status()
    vec = r.json().get("embedding") or []
    if not vec:
        raise RuntimeError("空向量")
    norm = sum(x * x for x in vec) ** 0.5 or 1.0
    return [round(x / norm, 5) for x in vec]


def kb_add_file(path, model="", progress=None):
    """把单个文件切片入库；能拿到 embedding 就存向量，否则退回关键词检索。"""
    path = os.path.abspath(path)
    try:
        st = os.stat(path)
    except Exception as exc:
        return 0, "读不到文件：%s" % exc
    if st.st_size > 30 * 1024 * 1024:
        return 0, "文件太大（>30MB），先拆分"
    text, err = extract_doc_text(path)
    if err:
        return 0, err
    if len(re.sub(r"\s+", "", text)) < 20:
        return 0, "没读到文字（扫描版 PDF 需要先 OCR）"
    pieces = chunk_text(text)
    if not pieces:
        return 0, "切片为空"
    idx = kb_load()
    idx["chunks"] = [c for c in idx["chunks"] if c.get("p") != path]
    idx["files"] = [f for f in idx["files"] if f.get("path") != path]
    model = model or idx.get("embed_model") or kb_embed_model_name()
    vecs = []
    if model:
        try:
            for i, piece in enumerate(pieces):
                vecs.append(kb_embed(piece, model))
                if progress and (i % 5 == 0 or i == len(pieces) - 1):
                    progress(i + 1, len(pieces))
        except Exception:
            vecs = []
    if vecs and len(vecs) != len(pieces):
        vecs = []
    for i, piece in enumerate(pieces):
        item = {"p": path, "n": i, "t": piece}
        if vecs:
            item["v"] = vecs[i]
        idx["chunks"].append(item)
    idx["files"].append({"path": path, "name": os.path.basename(path),
                         "mtime": int(st.st_mtime), "size": st.st_size,
                         "chunks": len(pieces), "vec": bool(vecs)})
    if vecs:
        idx["embed_model"] = model
    kb_save()
    return len(pieces), ""


def kb_collect(paths):
    out = []
    for p in paths or []:
        p = os.path.abspath(p)
        if os.path.isdir(p):
            for root, _dirs, files in os.walk(p):
                for f in files:
                    if f.startswith("~$"):
                        continue
                    if os.path.splitext(f)[1].lower() in KB_SUPPORTED_EXT:
                        out.append(os.path.join(root, f))
        elif os.path.isfile(p):
            if os.path.splitext(p)[1].lower() in KB_SUPPORTED_EXT:
                out.append(p)
    seen, uniq = set(), []
    for p in out:
        k = os.path.normcase(p)
        if k not in seen:
            seen.add(k)
            uniq.append(p)
    return uniq


def kb_search(query, k=KB_TOP_K):
    idx = kb_load()
    chunks = idx.get("chunks") or []
    if not chunks:
        return []
    model = idx.get("embed_model") or ""
    qv = None
    if model:
        try:
            qv = kb_embed(query, model)
        except Exception:
            qv = None
    scored = []
    qnorm = re.sub(r"[\s\W_]+", "", query.lower())
    qgrams = ({qnorm[i:i + 2] for i in range(len(qnorm) - 1)}
              if len(qnorm) > 1 else {qnorm})
    if qv:
        for c in chunks:
            v = c.get("v")
            if not v:
                continue
            scored.append((sum(a * b for a, b in zip(qv, v)), c))
        scored.sort(key=lambda x: -x[0])
        # 向量相似度对中文文档偏高，再用字面重合过滤掉明显不相关的段落
        keep = []
        for rank, (score, c) in enumerate(scored):
            if score < 0.30:
                continue
            t = re.sub(r"[\s\W_]+", "", (c.get("t") or "").lower())
            overlap = any(g in t for g in qgrams) if qgrams else False
            if overlap or (rank == 0 and score >= 0.75):
                keep.append((score, c))
        scored = keep
    else:
        q = re.sub(r"[\s\W_]+", "", query.lower())
        grams = {q[i:i + 2] for i in range(len(q) - 1)} if len(q) > 1 else {q}
        for c in chunks:
            t = re.sub(r"[\s\W_]+", "", (c.get("t") or "").lower())
            if not t:
                continue
            hit = sum(t.count(g) for g in grams)
            if not hit:
                continue
            scored.append((hit / (len(t) ** 0.5 + 1), c))
        scored.sort(key=lambda x: -x[0])
    return scored[:k]


def kb_stats():
    idx = kb_load()
    files = idx.get("files") or []
    chunks = idx.get("chunks") or []
    vec = sum(1 for c in chunks if c.get("v"))
    try:
        size = os.path.getsize(kb_index_path()) / 1048576.0
    except Exception:
        size = 0.0
    return {"files": len(files), "chunks": len(chunks), "vec": vec,
            "mode": ("向量" if vec else ("关键词" if chunks else "-")),
            "size": size, "model": idx.get("embed_model", "")}


OLLAMA_SETUP_URL = "https://ollama.com/download/OllamaSetup.exe"
OLLAMA_INSTALLER = os.path.join(tempfile.gettempdir(),
                                "LocalAIAgent_OllamaSetup.exe")


def find_ollama_exes():
    """查找本机已安装的 Ollama 启动器和命令行，返回 (app_exe, srv_exe)。"""
    dirs = [
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Ollama"),
        os.path.join(os.environ.get("ProgramFiles", ""), "Ollama"),
        os.path.join(os.environ.get("ProgramFiles(x86)", ""), "Ollama"),
    ]
    app_exe = srv_exe = ""
    for d in dirs:
        if not app_exe:
            p = os.path.join(d, "ollama app.exe")
            if os.path.exists(p):
                app_exe = p
        if not srv_exe:
            p = os.path.join(d, "ollama.exe")
            if os.path.exists(p):
                srv_exe = p
    if not srv_exe:
        srv_exe = shutil.which("ollama") or ""
    return app_exe, srv_exe


def download_file(url, dest, progress=None, timeout=(20, 120)):
    """流式下载到 dest，先写 .part 再改名；progress(done, total)。"""
    part = dest + ".part"
    headers = {"User-Agent": "LocalAIAgent/%s" % APP_VERSION}
    with requests.get(url, stream=True, timeout=timeout, headers=headers,
                      allow_redirects=True) as r:
        r.raise_for_status()
        try:
            total = int(r.headers.get("Content-Length") or 0)
        except (TypeError, ValueError):
            total = 0
        done = 0
        with open(part, "wb") as f:
            for chunk in r.iter_content(1024 * 256):
                if not chunk:
                    continue
                f.write(chunk)
                done += len(chunk)
                if progress:
                    progress(done, total)
    os.replace(part, dest)
    return dest


def verify_ollama_setup(path):
    """校验 Ollama 安装包的 Authenticode 签名，发行者必须是 Ollama Inc.。"""
    if os.name != "nt":
        return False, "仅支持 Windows"
    ps = ("$s = Get-AuthenticodeSignature -LiteralPath '%s'; "
          "if ($s.Status -eq 'Valid' -and $s.SignerCertificate -and "
          "($s.SignerCertificate.Subject -like '*O=Ollama Inc.*')) "
          "{ 'OK' } else { 'BAD:' + $s.Status }") % path.replace("'", "''")
    try:
        # 某些环境（如自带 pwsh 7 的终端）会污染 PSModulePath，导致
        # Windows PowerShell 5.1 加载不了 Security 模块；这里固定回系统默认路径。
        env = os.environ.copy()
        windir = os.environ.get("SystemRoot", r"C:\Windows")
        env["PSModulePath"] = os.pathsep.join([
            os.path.join(windir, "System32", "WindowsPowerShell",
                         "v1.0", "Modules"),
            os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"),
                         "WindowsPowerShell", "Modules"),
        ])
        out = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive",
             "-ExecutionPolicy", "Bypass", "-Command", ps],
            capture_output=True, timeout=60, creationflags=NO_WINDOW,
            env=env)
        raw = out.stdout or b""
        enc = "mbcs" if os.name == "nt" else "utf-8"
        txt = raw.decode(enc, "replace").strip()
        if txt == "OK":
            return True, ""
        err = (out.stderr or b"").decode(enc, "replace").strip()
        return False, txt or err[:160] or "签名状态异常"
    except Exception as exc:
        return False, str(exc)


def install_ollama(progress=None):
    """下载并静默安装官方 Ollama（无需管理员权限）；progress(text, fraction)。"""
    app_exe, srv_exe = find_ollama_exes()
    if app_exe or srv_exe:
        return True, "已找到本机 Ollama"
    dest = OLLAMA_INSTALLER

    def say(text, frac=None):
        if progress:
            try:
                progress(text, frac)
            except Exception:
                pass

    try:
        try:
            if os.path.exists(dest):
                os.remove(dest)
        except OSError:
            pass
        say("正在下载 Ollama 安装包（约 2 GB）…", 0.0)

        def dl(done, total):
            if total:
                say("正在下载 Ollama 安装包：%.0f / %.0f MB"
                    % (done / 1048576.0, total / 1048576.0),
                    min(1.0, done / float(total)))
            else:
                say("正在下载 Ollama 安装包：%.0f MB" % (done / 1048576.0),
                    None)

        download_file(OLLAMA_SETUP_URL, dest, progress=dl)
        say("正在校验 Ollama 安装包数字签名…", 1.0)
        ok, why = verify_ollama_setup(dest)
        if not ok:
            return False, "安装包签名校验失败，已取消安装（%s）" % why
        say("正在静默安装 Ollama…", 1.0)
        r = subprocess.run(
            [dest, "/VERYSILENT", "/NORESTART", "/SUPPRESSMSGBOXES"],
            timeout=1800, creationflags=NO_WINDOW)
        if r.returncode not in (0, 3010):
            return False, "Ollama 安装程序返回错误码 %s" % r.returncode
        for _ in range(60):
            app_exe, srv_exe = find_ollama_exes()
            if app_exe or srv_exe:
                return True, "Ollama 安装完成"
            time.sleep(1)
        return False, "安装程序已结束，但没有找到 Ollama 程序"
    except Exception as exc:
        return False, "下载或安装 Ollama 失败：%s" % exc
    finally:
        for p in (dest, dest + ".part"):
            try:
                if os.path.exists(p):
                    os.remove(p)
            except OSError:
                pass


def pull_ollama_model(name, progress=None, timeout=(15, 300)):
    """通过 Ollama /api/pull 下载模型；progress(status, fraction, done, total)。"""
    layers = {}
    note = ""
    with requests.post(OLLAMA_BASE + "/api/pull",
                       json={"model": name, "stream": True},
                       stream=True, timeout=timeout) as r:
        r.raise_for_status()
        for line in r.iter_lines(decode_unicode=True):
            if not line:
                continue
            try:
                obj = json.loads(line)
            except Exception:
                continue
            if obj.get("error"):
                raise RuntimeError(str(obj.get("error")))
            status = str(obj.get("status") or "")
            note = status
            digest = obj.get("digest")
            try:
                total = int(obj.get("total") or 0)
                completed = int(obj.get("completed") or 0)
            except (TypeError, ValueError):
                total = completed = 0
            if digest and total:
                layers[digest] = (completed, total)
            done = sum(v[0] for v in layers.values())
            tot = sum(v[1] for v in layers.values())
            frac = (done / float(tot)) if tot else None
            if progress:
                try:
                    progress(status, frac, done, tot)
                except Exception:
                    pass
            if status == "success":
                if progress:
                    try:
                        progress(status, 1.0, done, tot)
                    except Exception:
                        pass
                return True
    if "success" not in note.lower() and not layers:
        raise RuntimeError("Ollama 没有返回下载结果")
    return True


def ensure_ollama(timeout=25):
    """软件启动时确保 Ollama 在跑：没跑就自动把它拉起来。"""
    if ollama_alive():
        return True, "Ollama 已在运行"

    app_exe, srv_exe = find_ollama_exes()
    try:
        if app_exe:
            # 托盘版启动器，会自己拉起后台服务
            subprocess.Popen([app_exe], creationflags=NO_WINDOW, close_fds=True,
                             stdin=subprocess.DEVNULL,
                             stdout=subprocess.DEVNULL,
                             stderr=subprocess.DEVNULL)
            how = "ollama app.exe"
        elif srv_exe:
            subprocess.Popen([srv_exe, "serve"], creationflags=NO_WINDOW,
                             close_fds=True, stdin=subprocess.DEVNULL,
                             stdout=subprocess.DEVNULL,
                             stderr=subprocess.DEVNULL)
            how = "ollama serve"
        else:
            return False, "没找到 Ollama，请先安装（ollama.com/download）"
    except Exception as exc:
        return False, "启动 Ollama 失败：%s" % exc

    t0 = time.time()
    while time.time() - t0 < timeout:
        if ollama_alive():
            return True, "已自动启动 %s（%.0fs）" % (how, time.time() - t0)
        time.sleep(1)
    return False, "尝试启动 %s，但 %.0fs 内没连上" % (how, timeout)


def _cpu_name():
    try:
        import winreg
        key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                             r"HARDWARE\DESCRIPTION\System\CentralProcessor\0")
        try:
            val, _ = winreg.QueryValueEx(key, "ProcessorNameString")
            return " ".join(str(val).split())
        finally:
            winreg.CloseKey(key)
    except Exception:
        return platform.processor() or "未知 CPU"


def detect_hardware():
    """读取本机 CPU / 内存 / 显卡 / 磁盘，用于推荐模型。"""
    hw = {"cpu": _cpu_name(), "cores": 0, "threads": 0, "ram": 0.0,
          "gpu": "", "vram": 0.0, "driver": "", "gpu_temp": None,
          "disk_free": 0.0, "disk_total": 0.0, "disk_root": "",
          "os": "%s %s" % (platform.system(), platform.release())}
    if psutil is not None:
        try:
            hw["cores"] = psutil.cpu_count(logical=False) or 0
            hw["threads"] = psutil.cpu_count(logical=True) or 0
            hw["ram"] = round(psutil.virtual_memory().total / 1024 ** 3, 1)
        except Exception:
            pass
    nv = shutil.which("nvidia-smi") or os.path.join(
        os.environ.get("SystemRoot", r"C:\Windows"), "System32", "nvidia-smi.exe")
    if nv and os.path.exists(nv):
        try:
            out = subprocess.run(
                [nv, "--query-gpu=name,memory.total,driver_version,temperature.gpu",
                 "--format=csv,noheader,nounits"],
                capture_output=True, timeout=6, text=True, creationflags=NO_WINDOW)
            line = (out.stdout or "").strip().splitlines()[0]
            parts = [p.strip() for p in line.split(",")]
            hw["gpu"] = parts[0]
            hw["vram"] = round(float(parts[1]) / 1024, 1)
            hw["driver"] = parts[2]
            hw["gpu_temp"] = float(parts[3])
        except Exception:
            pass
    try:
        root = os.path.splitdrive(BASE_DIR)[0] or "C:"
        hw["disk_root"] = root
        d = shutil.disk_usage(root + "\\")
        hw["disk_free"] = round(d.free / 1024 ** 3, 1)
        hw["disk_total"] = round(d.total / 1024 ** 3, 1)
    except Exception:
        pass
    return hw


# ---------------------------------------------------------------- 本机软件识别

FRIENDLY_STEMS = {
    "chrome": "Google Chrome", "msedge": "Microsoft Edge", "firefox": "Firefox",
    "code": "VS Code", "winword": "Word", "excel": "Excel", "powerpnt": "PowerPoint",
    "wps": "WPS Office", "et": "WPS 表格", "wpp": "WPS 演示",
    "wechat": "微信", "weixin": "微信", "qq": "QQ", "qqnt": "QQ",
    "dingtalk": "钉钉", "feishu": "飞书", "jianyingpro": "剪映",
    "cloudmusic": "网易云音乐", "qqmusic": "QQ 音乐",
    "potplayermini64": "PotPlayer", "potplayermini": "PotPlayer",
    "7zfm": "7-Zip", "bandizip": "Bandizip", "everything": "Everything",
    "steam": "Steam", "obs64": "OBS Studio", "pycharm64": "PyCharm",
    "idea64": "IntelliJ IDEA", "devenv": "Visual Studio",
    "photoshop": "Photoshop", "notepad++": "Notepad++",
    "sublime_text": "Sublime Text", "acrobat": "Acrobat Reader",
    "acrord32": "Acrobat Reader", "winrar": "WinRAR",
    "notepad": "记事本", "calc": "计算器", "mspaint": "画图",
    "explorer": "文件资源管理器", "cmd": "命令提示符",
    "powershell": "PowerShell", "pwsh": "PowerShell 7",
    "taskmgr": "任务管理器", "snippingtool": "截图工具",
    "doubao": "豆包", "telegram": "Telegram", "discord": "Discord",
    "notion": "Notion", "slack": "Slack", "spotify": "Spotify",
    "todesk": "ToDesk", "sunlogin": "向日葵", "anydesk": "AnyDesk",
    "teamviewer": "TeamViewer", "vmware": "VMware", "virtualbox": "VirtualBox",
}

APP_BAD_WORDS = ("update", "hotfix", "visual c++", "runtime", "redistributable",
                 "driver", "sdk", "webview", "kb", "unins", "setup", "helper",
                 "anticheat", "anti-cheat", "easy anti", "battleye", "vanguard",
                 "denuvo")

APP_KNOWN_CANDIDATES = [
    ("VS Code", [r"D:\Microsoft VS Code\Code.exe",
                 r"%LOCALAPPDATA%\Programs\Microsoft VS Code\Code.exe",
                 r"%ProgramFiles%\Microsoft VS Code\Code.exe"]),
    ("Google Chrome", [r"%ProgramFiles%\Google\Chrome\Application\chrome.exe",
                       r"%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"]),
    ("Microsoft Edge", [r"%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe",
                        r"%ProgramFiles%\Microsoft\Edge\Application\msedge.exe"]),
    ("Firefox", [r"%ProgramFiles%\Mozilla Firefox\firefox.exe",
                 r"%ProgramFiles(x86)%\Mozilla Firefox\firefox.exe"]),
    ("微信", [r"%ProgramFiles%\Tencent\Weixin\Weixin.exe",
              r"%ProgramFiles%\Tencent\WeChat\WeChat.exe",
              r"%ProgramFiles(x86)%\Tencent\WeChat\WeChat.exe"]),
    ("QQ", [r"%ProgramFiles%\Tencent\QQNT\QQ.exe"]),
    ("钉钉", [r"%ProgramFiles(x86)%\DingDing\main\current\DingTalk.exe",
              r"%ProgramFiles%\DingDing\main\current\DingTalk.exe"]),
    ("飞书", [r"%LOCALAPPDATA%\Feishu\Feishu.exe",
              r"%ProgramFiles%\Feishu\Feishu.exe"]),
    ("剪映", [r"%LOCALAPPDATA%\JianyingPro\Apps\JianyingPro.exe",
              r"%ProgramFiles%\JianyingPro\Apps\JianyingPro.exe"]),
    ("网易云音乐", [r"%ProgramFiles(x86)%\Netease\CloudMusic\cloudmusic.exe",
                    r"%ProgramFiles%\Netease\CloudMusic\cloudmusic.exe"]),
    ("QQ 音乐", [r"%ProgramFiles(x86)%\Tencent\QQMusic\QQMusic.exe"]),
    ("PotPlayer", [r"%ProgramFiles%\DAUM\PotPlayer\PotPlayerMini64.exe",
                   r"%ProgramFiles(x86)%\DAUM\PotPlayer\PotPlayerMini.exe"]),
    ("7-Zip", [r"%ProgramFiles%\7-Zip\7zFM.exe"]),
    ("Bandizip", [r"%ProgramFiles%\Bandizip\Bandizip.exe"]),
    ("Everything", [r"%ProgramFiles%\Everything\Everything.exe",
                    r"%ProgramFiles(x86)%\Everything\Everything.exe"]),
    ("Steam", [r"%ProgramFiles(x86)%\Steam\steam.exe",
               r"%ProgramFiles%\Steam\steam.exe",
               r"%LOCALAPPDATA%\Programs\Steam\steam.exe"]),
    ("OBS Studio", [r"%ProgramFiles%\obs-studio\bin\64bit\obs64.exe"]),
    ("Notepad++", [r"%ProgramFiles%\Notepad++\notepad++.exe"]),
    ("Sublime Text", [r"%ProgramFiles%\Sublime Text\sublime_text.exe"]),
    ("PyCharm", [r"%ProgramFiles%\JetBrains\*\bin\pycharm64.exe"]),
    ("IntelliJ IDEA", [r"%ProgramFiles%\JetBrains\*\bin\idea64.exe"]),
    ("Visual Studio", [r"%ProgramFiles%\Microsoft Visual Studio\*\*\Common7\IDE\devenv.exe"]),
    ("Photoshop", [r"%ProgramFiles%\Adobe\Adobe Photoshop *\Photoshop.exe"]),
    ("Premiere Pro", [r"%ProgramFiles%\Adobe\Adobe Premiere Pro *\Adobe Premiere Pro.exe"]),
    ("WPS Office", [r"%LOCALAPPDATA%\Kingsoft\WPS Office\*\office6\wps.exe",
                    r"%ProgramFiles%\Kingsoft\WPS Office\*\office6\wps.exe"]),
    ("Word", [r"%ProgramFiles%\Microsoft Office\root\Office*\WINWORD.EXE",
              r"%ProgramFiles(x86)%\Microsoft Office\root\Office*\WINWORD.EXE"]),
    ("Excel", [r"%ProgramFiles%\Microsoft Office\root\Office*\EXCEL.EXE",
               r"%ProgramFiles(x86)%\Microsoft Office\root\Office*\EXCEL.EXE"]),
]

APP_BUILTINS = [
    ("记事本", [r"%SystemRoot%\System32\notepad.exe"]),
    ("计算器", [r"%SystemRoot%\System32\calc.exe"]),
    ("画图", [r"%SystemRoot%\System32\mspaint.exe"]),
    ("文件资源管理器", [r"%SystemRoot%\explorer.exe"]),
    ("命令提示符", [r"%SystemRoot%\System32\cmd.exe"]),
    ("PowerShell", [r"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"]),
    ("任务管理器", [r"%SystemRoot%\System32\taskmgr.exe"]),
    ("截图工具", [r"%SystemRoot%\System32\SnippingTool.exe"]),
]


def _bad_app_name(name):
    low = (name or "").lower()
    return (not low) or any(w in low for w in APP_BAD_WORDS)


def _junk_exe(stem, path):
    low = (stem or "").lower()
    if "setup" in low or "install" in low or low.startswith(("unins", "update", "updater")):
        return True
    if low in ("officeclicktorun", "eaappofflineinstaller", "vc_redist.x64",
               "vc_redist.x86", "python-3.13.15-amd64"):
        return True
    lowpath = (path or "").lower()
    for frag in ("\\package cache\\", "\\windowsapps\\", "\\installer\\",
                 "\\$patchcache$\\", "\\common files\\microsoft shared\\clicktorun\\"):
        if frag in lowpath:
            return True
    return False


def detect_local_apps():
    """扫描本机可调用的软件：常见软件 + 注册表 App Paths + 安装记录。"""
    found = {}
    found_stem = {}
    found_name = {}

    def add(name, path):
        path = os.path.expandvars(str(path or "")).strip().strip('"')
        if not path or not os.path.isfile(path):
            return
        if not path.lower().endswith(".exe"):
            return
        path = os.path.abspath(path)
        stem = os.path.splitext(os.path.basename(path))[0].lower()
        if _junk_exe(stem, path):
            return
        key = os.path.normcase(path)
        name = (name or stem).strip()
        if _bad_app_name(name):
            return
        nkey = re.sub(r"[^0-9a-z\u4e00-\u9fff]", "", name.lower())
        if nkey in found_name:
            return
        if stem in found_stem:
            prev = found.get(found_stem[stem])
            if prev and len(name) > len(prev["name"]):
                prev["name"] = name
            return
        found_stem[stem] = key
        found_name[nkey] = key
        found[key] = {"name": name, "path": path}

    for name, patterns in APP_KNOWN_CANDIDATES + APP_BUILTINS:
        for pat in patterns:
            try:
                for p in globmod.glob(os.path.expandvars(pat)):
                    add(name, p)
            except Exception:
                continue

    try:
        import winreg
        roots = (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER)
        # 1) App Paths：已注册的程序（浏览器、Office、解压工具等）
        for root in roots:
            try:
                key = winreg.OpenKey(root,
                                     r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths")
            except OSError:
                continue
            i = 0
            while True:
                try:
                    sub = winreg.EnumKey(key, i)
                except OSError:
                    break
                i += 1
                try:
                    with winreg.OpenKey(key, sub) as sk:
                        val = winreg.QueryValueEx(sk, "")[0]
                except OSError:
                    continue
                stem = os.path.splitext(os.path.basename(str(val)))[0].lower()
                if stem not in FRIENDLY_STEMS:
                    continue          # App Paths 里很多内部组件，只收常见软件
                add(FRIENDLY_STEMS.get(stem, stem), val)

        # 2) 卸载列表：拿中文显示名 + 安装图标里的 exe
        uninstall = [
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall"),
            (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
        ]
        for root, subpath in uninstall:
            try:
                key = winreg.OpenKey(root, subpath)
            except OSError:
                continue
            i = 0
            while True:
                try:
                    sub = winreg.EnumKey(key, i)
                except OSError:
                    break
                i += 1
                try:
                    with winreg.OpenKey(key, sub) as sk:
                        display = str(winreg.QueryValueEx(sk, "DisplayName")[0])
                        try:
                            icon = str(winreg.QueryValueEx(sk, "DisplayIcon")[0])
                        except OSError:
                            icon = ""
                except OSError:
                    continue
                if _bad_app_name(display):
                    continue
                if display.startswith("Microsoft "):
                    continue          # Office 组件/运行库太多，Word/Excel 已单独识别
                display = re.sub(r"\s*版本\s*\d.*$", "", display).strip()
                display = re.sub(r"\s*\(\s*\d[\d.]*\s*\)$", "", display).strip()
                display = re.sub(r"\s+\d+(?:\.\d+){1,}$", "", display).strip()
                if not display or "64-bit" in display or "64 位" in display:
                    continue
                if display in ("照片", "邮件", "日历", "地图", "相机", "天气", "商店"):
                    continue
                icon = icon.split(",")[0].strip().strip('"')
                if "onedrive" in icon.lower():
                    continue
                if icon.lower().endswith(".exe"):
                    add(display[:40], icon)
    except Exception:
        pass

    apps = list(found.values())
    apps.sort(key=lambda a: a["name"].lower())
    return apps[:80]


# 常见可跑在 Ollama 上的模型：名称、Q4 体积(GB)、说明、标签
MODEL_CATALOG = [
    ("qwen2.5-coder:3b", 2.0, "轻量代码模型，老机器/核显也能跑", "快速"),
    ("qwen2.5-coder:7b", 4.7, "代码与日常任务最均衡，默认推荐；上下文拉 16k/32k 直接改 num_ctx 就行，不用另装变体", "均衡"),
    ("qwen3.5:9b", 6.6, "9B，支持思考过程、识图和原生工具调用", "强推理"),
    ("deepseek-r1:7b", 4.7, "中文推理带思考链，回答偏慢", "强推理"),
    ("qwen3:14b", 9.0, "14B，需要 10GB 以上显存", "大模型"),
    ("qwen3:32b", 20.0, "32B，需要 24GB 显存，笔记本基本跑不动", "大模型"),
]


def recommend_models(hw):
    """按显存（没有独显就按可用内存）挑能舒服跑起来的模型。"""
    vram = float(hw.get("vram") or 0)
    ram = float(hw.get("ram") or 0)
    budget = vram if vram > 0 else max(0.0, ram - 4.0)
    priority = {"均衡": 0, "强推理": 1, "长上下文": 2, "快速": 3, "大模型": 4}
    recs = []
    for idx, (name, size, note, tag) in enumerate(MODEL_CATALOG):
        if size <= budget * 0.85:
            recs.append((priority.get(tag, 9), idx, name, size, note, tag))
    if not recs:
        return [MODEL_CATALOG[0]]
    recs.sort(key=lambda r: (r[0], r[1]))
    return [(r[2], r[3], r[4], r[5]) for r in recs[:5]]


def resolve_path(path):
    """相对路径按当前项目目录解析。"""
    path = os.path.expandvars(os.path.expanduser(str(path).strip().strip('"')))
    if os.path.isabs(path):
        return path
    if PROJECT_DIR:
        return os.path.normpath(os.path.join(PROJECT_DIR, path))
    return os.path.abspath(path)


def find_vscode():
    candidates = [
        shutil.which("code"),
        shutil.which("code.cmd"),
        r"D:\Microsoft VS Code\bin\code.cmd",
        os.path.expandvars(r"%LOCALAPPDATA%\Programs\Microsoft VS Code\bin\code.cmd"),
        r"C:\Program Files\Microsoft VS Code\bin\code.cmd",
    ]
    for item in candidates:
        if item and os.path.exists(item):
            return item
    return ""


def find_gcc():
    candidates = [
        shutil.which("gcc"),
        shutil.which("gcc.exe"),
        r"D:\mingw64\bin\gcc.exe",
        r"C:\mingw64\bin\gcc.exe",
        os.path.expandvars(r"%ProgramFiles%\mingw64\bin\gcc.exe"),
    ]
    for item in candidates:
        if item and os.path.exists(item):
            return item
    return ""


# ---------------------------------------------------------------- 硬件监控

class SysMonitor:
    """CPU / 内存 / GPU 采样。GPU 走 nvidia-smi，没显卡就跳过。"""

    def __init__(self):
        self.nv = shutil.which("nvidia-smi")
        if not self.nv:
            # PATH 被裁剪时（某些终端/打包环境）which 找不到，直接按标准路径兜底
            cand = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"),
                                "System32", "nvidia-smi.exe")
            if os.path.exists(cand):
                self.nv = cand
        self.gpu_name = ""
        self._first = True
        if self.nv:
            try:
                out = subprocess.run(
                    [self.nv, "--query-gpu=name", "--format=csv,noheader"],
                    capture_output=True, timeout=5, text=True,
                    creationflags=NO_WINDOW)
                self.gpu_name = (out.stdout or "").strip().splitlines()[0][:40]
            except Exception:
                self.nv = None

    def sample(self):
        data = {
            "cpu": 0.0, "ram_pct": 0.0, "ram_used": 0.0, "ram_total": 0.0,
            "gpu": None, "vram_used": None, "vram_total": None,
            "gpu_temp": None, "gpu_name": self.gpu_name,
        }
        if psutil is not None:
            try:
                # 固定短采样窗口：间隔太短（或刚被别处采样过）会读到 0%
                data["cpu"] = round(psutil.cpu_percent(interval=0.12), 1)
                mem = psutil.virtual_memory()
                data["ram_pct"] = round(mem.percent, 1)
                data["ram_used"] = round(mem.used / 1024 ** 3, 1)
                data["ram_total"] = round(mem.total / 1024 ** 3, 1)
                self._first = False
            except Exception:
                pass
        if self.nv:
            try:
                out = subprocess.run(
                    [self.nv, "--query-gpu=utilization.gpu,memory.used,memory.total,temperature.gpu",
                     "--format=csv,noheader,nounits"],
                    capture_output=True, timeout=4, text=True,
                    creationflags=NO_WINDOW)
                line = (out.stdout or "").strip().splitlines()[0]
                parts = [p.strip() for p in line.split(",")]
                data["gpu"] = float(parts[0])
                data["vram_used"] = round(float(parts[1]) / 1024, 1)
                data["vram_total"] = round(float(parts[2]) / 1024, 1)
                data["gpu_temp"] = float(parts[3])
            except Exception:
                pass
        return data


def sysinfo_line(info):
    """用于写进日志的一行硬件状态。"""
    if not info:
        return ""
    gpu = "-" if info.get("gpu") is None else "%d%%" % info["gpu"]
    vram = "-" if not info.get("vram_used") else "%.1f/%.1fG" % (
        info["vram_used"], info["vram_total"])
    return "CPU %s%% | RAM %s%% | GPU %s %s" % (
        info.get("cpu", 0), info.get("ram_pct", 0), gpu, vram)


class C:
    """Apple DESIGN.md（awesome-design-md / apple）设计令牌。

    白色 / 羊皮纸色交替表面、近黑墨色文字、单一 Action Blue 强调色、
    极细发丝分隔线、胶囊按钮；不使用装饰性渐变和卡片投影。
    """
    # 表面：羊皮纸画布 + 白色磁贴
    BG = "#f5f5f7"           # parchment
    PANEL = "#ffffff"        # white card / tile
    PANEL2 = "#f5f5f7"       # 次级填充（胶囊 / 输入框 / 搜索框）
    PEARL = "#fafafc"        # pearl button / input surface
    BORDER = "#e0e0e0"       # hairline
    DIVIDER = "#f0f0f0"      # divider-soft
    TRACK = "#e8e8ed"        # progress track
    HOVER = "#e8e8ed"        # neutral hover
    # 文字
    TEXT = "#1d1d1f"         # ink
    INK_SOFT = "#333333"     # muted-80
    MUTED = "#7a7a7a"        # muted-48
    # 强调色：单一 Action Blue
    ACCENT = "#0066cc"
    ACCENT_HOVER = "#0071e3"
    ACCENT_SOFT = "#e8f2ff"
    ACCENT_ON_DARK = "#2997ff"
    # 全局导航（纯黑）
    NAV_BG = "#000000"
    NAV_TEXT = "#ffffff"
    NAV_MUTED = "#a1a1a6"
    NAV_HOVER = "#1d1d1f"
    # 语义色（仅状态 / 数据可视化小面积使用）
    GREEN = "#1d8a4e"
    ORANGE = "#b25000"
    RED = "#d70015"
    PURPLE = "#5aa7f0"       # 上下文构成图第三段（蓝色系浅调）


class FlatCheck(tk.Frame):
    """浅色界面自绘勾选框：勾选 = Action Blue 实心块 + 白勾，未选 = 白底灰描边。

    ttk 的 clam 主题在勾选时画的是「方框里打叉」，跟界面不搭，所以自己画。
    接口跟 ttk.Checkbutton 一致（text / variable / command），可直接 pack。
    """

    def __init__(self, master, text="", variable=None, command=None,
                 font=None, fg=None, bg=None, size=None):
        try:
            base_bg = bg or master.cget("background")
        except Exception:
            base_bg = bg or C.PANEL
        super().__init__(master, bg=base_bg, bd=0, highlightthickness=0,
                         cursor="hand2")
        self.var = variable if variable is not None else tk.BooleanVar(value=False)
        self.command = command
        self._bg = base_bg
        try:
            scale = float(self.winfo_fpixels("1i")) / 96.0
        except Exception:
            scale = 1.0
        self.box = int(size or max(14, round(15 * scale)))
        self.cv = tk.Canvas(self, width=self.box, height=self.box, bg=base_bg,
                            bd=0, highlightthickness=0, cursor="hand2")
        self.cv.pack(side="left")
        self.lbl = tk.Label(self, text=tr(text), bg=base_bg, fg=fg or C.TEXT,
                            font=font or (UI_FONT, 9), cursor="hand2")
        self.lbl.pack(side="left", padx=(int(6 * scale), 0))
        for w in (self.cv, self.lbl):
            w.bind("<Button-1>", self._toggle)
        self._trace = self.var.trace_add("write", lambda *_: self._draw())
        self._draw()

    def _round_rect(self, x1, y1, x2, y2, r, **kw):
        pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r,
               x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
               x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
        return self.cv.create_polygon(pts, smooth=True, **kw)

    def _draw(self):
        cv, b = self.cv, self.box
        cv.delete("all")
        r = max(3, int(b * 0.26))
        if bool(self.var.get()):
            self._round_rect(1, 1, b - 1, b - 1, r,
                             fill=C.ACCENT, outline=C.ACCENT)
            cv.create_line(b * 0.27, b * 0.52, b * 0.43, b * 0.68,
                           b * 0.74, b * 0.33, fill="#ffffff",
                           width=max(2, int(b / 7.5)),
                           capstyle="round", joinstyle="round")
        else:
            self._round_rect(1, 1, b - 1, b - 1, r,
                             fill=C.PANEL, outline="#c7c7cc")

    def _toggle(self, _evt=None):
        self.var.set(not bool(self.var.get()))
        if self.command:
            try:
                self.command()
            except Exception:
                pass

    def destroy(self):
        try:
            self.var.trace_remove("write", self._trace)
        except Exception:
            pass
        super().destroy()


class PillButton(tk.Canvas):
    """Apple 风格胶囊按钮（Canvas 自绘，支持 fill='x' 自适应宽度）。

    kind: primary（Action Blue 实心）/ secondary（蓝描边）/ pearl / dark。
    按压时只做轻微状态切换，不加阴影，保持扁平安静的界面语言。
    """

    def __init__(self, master, text="", command=None, kind="primary",
                 height=34, padx=18, font=None, bg=None, min_width=0):
        try:
            base_bg = bg or master.cget("background")
        except Exception:
            base_bg = bg or C.PANEL
        self._font = font or (UI_FONT, 9, "bold")
        self._padx = int(padx)
        self._h = int(height)
        self._text = str(tr(text))
        self._command = command
        self._kind = kind
        self._bg = base_bg
        self._enabled = True
        self._hover = False
        self._pressed = False
        try:
            from tkinter import font as tkfont
            nat = tkfont.Font(font=self._font).measure(self._text) + 2 * self._padx
        except Exception:
            nat = len(self._text) * 14 + 2 * self._padx
        nat = max(int(min_width), int(nat), 28)
        super().__init__(master, width=nat, height=self._h, bg=base_bg,
                         highlightthickness=0, bd=0, cursor="hand2")
        self._draw_w = nat
        self.bind("<Configure>", self._on_configure)
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self._draw()

    def _palette(self):
        if not self._enabled:
            return "#e8e8ed", "#e8e8ed", "#a1a1a6"
        if self._kind == "secondary":
            fill, outline, fg = C.PANEL, C.ACCENT, C.ACCENT
            if self._pressed:
                fill = "#d6e8ff"
            elif self._hover:
                fill = C.ACCENT_SOFT
            return fill, outline, fg
        if self._kind == "pearl":
            fill, outline, fg = C.PEARL, C.BORDER, C.TEXT
            if self._pressed:
                fill = "#ebebed"
            elif self._hover:
                fill = C.PANEL2
            return fill, outline, fg
        if self._kind == "dark":
            fill = "#333333" if (self._pressed or self._hover) else C.TEXT
            return fill, fill, "#ffffff"
        # primary
        fill = C.ACCENT
        if self._pressed:
            fill = "#0055aa"
        elif self._hover:
            fill = C.ACCENT_HOVER
        return fill, fill, "#ffffff"

    def _draw(self):
        self.delete("all")
        w = max(8, getattr(self, "_draw_w", 0) or self.winfo_width())
        if w <= 1:
            w = int(self.cget("width") or 80)
        h = max(8, self.winfo_height() or self._h)
        if h <= 1:
            h = self._h
        fill, outline, fg = self._palette()
        r = h / 2.0
        pts = [1 + r, 1, w - 1 - r, 1, w - 1, 1, w - 1, 1 + r,
               w - 1, h - 1 - r, w - 1, h - 1, w - 1 - r, h - 1,
               1 + r, h - 1, 1, h - 1, 1, h - 1 - r, 1, 1 + r, 1, 1]
        self.create_polygon(pts, smooth=True, fill=fill, outline=outline,
                            width=1)
        self.create_text(w / 2.0, h / 2.0, text=self._text, fill=fg,
                         font=self._font)

    def _on_configure(self, event):
        try:
            self._draw_w = event.width
            self._draw()
        except Exception:
            pass

    def _on_enter(self, _event=None):
        if self._enabled:
            self._hover = True
            self._draw()

    def _on_leave(self, _event=None):
        self._hover = False
        self._pressed = False
        self._draw()

    def _on_press(self, _event=None):
        if not self._enabled:
            return
        self._pressed = True
        self._draw()

    def _on_release(self, event=None):
        if not self._enabled:
            return
        was_pressed = self._pressed
        self._pressed = False
        self._draw()
        if not was_pressed:
            return
        if event is not None:
            w = max(1, self.winfo_width())
            h = max(1, self.winfo_height())
            if not (0 <= event.x <= w and 0 <= event.y <= h):
                return
        if self._command:
            self._command()

    def set_text(self, text):
        self._text = str(text)
        try:
            from tkinter import font as tkfont
            nat = tkfont.Font(font=self._font).measure(self._text) + 2 * self._padx
            w = max(28, int(nat))
            self.configure(width=w)
            self._draw_w = w
        except Exception:
            pass
        self._draw()

    def set_enabled(self, ok):
        self._enabled = bool(ok)
        self.configure(cursor="hand2" if ok else "arrow")
        self._draw()


# ---------------------------------------------------------------- Ollama 客户端

class EmptyResponse(Exception):
    pass


def metrics_from(chunk):
    """从 Ollama 返回体提取 token 与速度。"""
    pe = int(chunk.get("prompt_eval_count") or 0)
    ec = int(chunk.get("eval_count") or 0)
    ped = float(chunk.get("prompt_eval_duration") or 0)
    evd = float(chunk.get("eval_duration") or 0)
    td = float(chunk.get("total_duration") or 0)
    return {
        "prompt_tokens": pe,
        "output_tokens": ec,
        "prefill_tps": round(pe / (ped / 1e9), 2) if ped > 0 else 0.0,
        "decode_tps": round(ec / (evd / 1e9), 2) if evd > 0 else 0.0,
        "total_sec": round(td / 1e9, 3),
    }


class OllamaClient:
    def __init__(self, base):
        self.base = base
        self.session = requests.Session()
        self._resp = None
        self._resps = []            # 所有还在读取的流式响应（含被放弃的旧请求）
        self._resp_lock = threading.Lock()

    @staticmethod
    def _kill_response(r):
        try:
            raw = r.raw
            sock = None
            try:
                sock = raw._fp.fp.raw._sock
            except Exception:
                try:
                    sock = raw._connection.sock
                except Exception:
                    sock = None
            if sock is not None:
                try:
                    sock.shutdown(socket.SHUT_RDWR)
                except Exception:
                    pass
                if os.name == "nt":
                    # Windows 上 shutdown 唤不醒另一个线程里阻塞的 recv，
                    # 必须真正 closesocket；makefile() 会把 _io_refs 加 1，
                    # 先清零再 close() 才会立刻关掉底层句柄。
                    try:
                        sock._io_refs = 0
                    except Exception:
                        pass
                try:
                    sock.close()
                except Exception:
                    pass
        except Exception:
            pass
        try:
            r.close()
        except Exception:
            pass

    def abort(self):
        """用户点「停止」时立即掐断正在读的响应流（含上一条没退干净的旧流）。"""
        with self._resp_lock:
            rs = list(self._resps)
            self._resps = []
            self._resp = None
        for r in rs:
            self._kill_response(r)

    def list_models(self):
        r = self.session.get(self.base + "/api/tags", timeout=6)
        r.raise_for_status()
        return [m.get("name", "") for m in r.json().get("models", []) if m.get("name")]

    def model_size(self, model):
        """模型文件大小（GB），用来判断这块显存能不能整块放下。"""
        if not getattr(self, "_sizes", None):
            try:
                r = self.session.get(self.base + "/api/tags", timeout=6)
                self._sizes = {(m.get("name") or ""): (m.get("size") or 0) / 1e9
                               for m in r.json().get("models", [])}
            except Exception:
                self._sizes = {}
        return self._sizes.get(model) or 0.0

    def context_length(self, model):
        """查询模型实际生效的上下文长度（token）：优先 Modelfile 里的 num_ctx。"""
        try:
            r = self.session.post(self.base + "/api/show", json={"model": model}, timeout=8)
            r.raise_for_status()
            data = r.json()
            params = data.get("parameters") or ""
            hit = re.search(r"num_ctx\s+(\d+)", params)
            if hit:
                return int(hit.group(1))
            info = data.get("model_info") or {}
            for key, val in info.items():
                if key.endswith(".context_length") and val:
                    return int(val)
        except Exception:
            pass
        return None

    def chat(self, model, messages, tools=None, on_token=None, timeout=600,
             on_think=None, num_ctx=0, stop=None):
        payload = {"model": model, "messages": messages, "stream": True,
                   "keep_alive": "30m"}
        if tools:
            payload["tools"] = tools
        if num_ctx:
            payload["options"] = {"num_ctx": int(num_ctx)}
        try:
            return self._chat_stream(payload, on_token, timeout, on_think, stop)
        except EmptyResponse:
            if stop is not None and stop.is_set():
                return {"role": "assistant", "content": ""}, metrics_from({})
            payload["stream"] = False
            return self._chat_once(payload, timeout)

    def _chat_stream(self, payload, on_token, timeout, on_think=None, stop=None):
        url = self.base + "/api/chat"
        # 每次请求用独立连接：旧请求还没退干净时，新一轮也能立刻发起
        with requests.post(url, json=payload, stream=True,
                           timeout=(10, timeout)) as r:
            if r.status_code != 200:
                raise RuntimeError("HTTP %s: %s" % (r.status_code, r.text[:300]))
            with self._resp_lock:
                self._resp = r
                self._resps.append(r)
            content, thinking, tool_calls, seen, final = [], [], [], set(), {}
            try:
                if stop is not None and stop.is_set():
                    return {"role": "assistant", "content": ""}, metrics_from({})
                for raw in r.iter_lines(decode_unicode=False):
                    if stop is not None and stop.is_set():
                        break
                    if not raw:
                        continue
                    try:
                        chunk = json.loads(raw.decode("utf-8", "ignore"))
                    except Exception:
                        continue
                    if chunk.get("error"):
                        raise RuntimeError(chunk["error"])
                    msg = chunk.get("message") or {}
                    piece = msg.get("content") or ""
                    if piece:
                        content.append(piece)
                        if on_token:
                            on_token(piece)
                    think = msg.get("thinking") or ""
                    if think:
                        thinking.append(think)
                        if on_think:
                            on_think(think)
                    for tc in msg.get("tool_calls") or []:
                        fn = tc.get("function") or {}
                        key = (fn.get("name"), json.dumps(fn.get("arguments"), ensure_ascii=False, sort_keys=True, default=str))
                        if key not in seen:
                            seen.add(key)
                            tool_calls.append(tc)
                    if chunk.get("done"):
                        final = chunk
                        break
            except Exception:
                if stop is None or not stop.is_set():
                    raise
            finally:
                with self._resp_lock:
                    if r in self._resps:
                        self._resps.remove(r)
                    if self._resp is r:
                        self._resp = None

        text = "".join(content)
        if not text and not tool_calls:
            if stop is not None and stop.is_set():
                return {"role": "assistant", "content": ""}, metrics_from(final)
            raise EmptyResponse()
        message = {"role": "assistant", "content": text}
        if thinking:
            message["thinking"] = "".join(thinking)
        if tool_calls:
            message["tool_calls"] = tool_calls
        return message, metrics_from(final)

    def _chat_once(self, payload, timeout):
        url = self.base + "/api/chat"
        r = self.session.post(url, json=payload, timeout=(10, timeout))
        if r.status_code != 200:
            raise RuntimeError("HTTP %s: %s" % (r.status_code, r.text[:300]))
        data = r.json()
        if data.get("error"):
            raise RuntimeError(data["error"])
        return data.get("message") or {"role": "assistant", "content": ""}, metrics_from(data)


# ---------------------------------------------------------------- 工具实现

GATE = None  # ConfirmGate，运行时注入


def set_clipboard(text):
    """用 Win32 API 写剪贴板（支持中文）。"""
    try:
        import ctypes
        from ctypes import wintypes

        u32 = ctypes.windll.user32
        k32 = ctypes.windll.kernel32
        k32.GlobalAlloc.restype = ctypes.c_void_p
        k32.GlobalLock.restype = ctypes.c_void_p
        k32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
        k32.GlobalLock.argtypes = [ctypes.c_void_p]
        k32.GlobalUnlock.argtypes = [ctypes.c_void_p]
        u32.SetClipboardData.argtypes = [wintypes.UINT, ctypes.c_void_p]

        if not u32.OpenClipboard(None):
            return False
        try:
            u32.EmptyClipboard()
            data = text.encode("utf-16-le") + b"\x00\x00"
            handle = k32.GlobalAlloc(0x0002, len(data))
            if not handle:
                return False
            ptr = k32.GlobalLock(handle)
            ctypes.memmove(ptr, data, len(data))
            k32.GlobalUnlock(handle)
            u32.SetClipboardData(13, handle)  # CF_UNICODETEXT
        finally:
            u32.CloseClipboard()
        return True
    except Exception:
        return False


def _latest_shot():
    if not os.path.isdir(SHOT_DIR):
        return None
    files = [os.path.join(SHOT_DIR, f) for f in os.listdir(SHOT_DIR) if f.lower().endswith(".png")]
    if not files:
        return None
    return max(files, key=os.path.getmtime)


def _strip_html(html):
    html = re.sub(r"(?is)<(script|style|noscript)[^>]*>.*?</\1>", " ", html)
    html = re.sub(r"(?is)<br\s*/?>", "\n", html)
    html = re.sub(r"(?is)</(p|div|li|h[1-6]|tr)>", "\n", html)
    html = re.sub(r"(?s)<[^>]+>", " ", html)
    html = (html.replace("&nbsp;", " ").replace("&amp;", "&").replace("&lt;", "<")
                .replace("&gt;", ">").replace("&quot;", '"'))
    html = re.sub(r"[ \t\u3000]+", " ", html)
    html = re.sub(r"\n\s*\n+", "\n\n", html)
    return html.strip()


TOOLS = []


def tool(name, desc, props=None, required=None, risky=True, preview=None):
    """注册一个工具。risky=True 表示执行前要用户确认；preview 用来生成确认弹窗里的预览内容。"""

    def deco(fn):
        TOOLS.append({
            "name": name,
            "desc": desc,
            "risky": risky,
            "fn": fn,
            "preview": preview,
            "spec": {
                "type": "function",
                "function": {
                    "name": name,
                    "description": desc,
                    "parameters": {
                        "type": "object",
                        "properties": props or {},
                        "required": required or [],
                    },
                },
            },
        })
        return fn

    return deco


@tool("open_program", "打开任意程序或文件（每次都会弹窗确认，适合用户临时指定一个路径）；"
      "启动用户已允许的软件请改用 launch_app",
      {"name": {"type": "string", "description": "程序名或文件路径"}})
def t_open_program(name):
    try:
        os.startfile(name)  # noqa: 优先走 ShellExecute
        return "已启动：%s" % name
    except OSError:
        subprocess.Popen(name, shell=True, creationflags=NO_WINDOW)
        return "已尝试启动：%s" % name


@tool("open_url", "在默认浏览器里打开一个网址；用户让你打开某个网站、网页、搜索结果时用",
      {"url": {"type": "string", "description": "完整网址，例如 https://www.baidu.com"}})
def t_open_url(url):
    url = (url or "").strip()
    if not url:
        return "失败：网址为空"
    if not url.lower().startswith(("http://", "https://")):
        url = "https://" + url
    try:
        os.startfile(url)
        return "已在浏览器打开：%s" % url
    except Exception as exc:
        return "失败：%s" % exc


def _local_app_permission():
    cfg = load_config()
    return bool(cfg.get("allow_local_apps")), (cfg.get("allowed_apps") or [])


@tool("list_local_apps", "查看用户在设置里允许 AI 调用的本机软件清单；启动软件前先调用它", {},
      risky=False)
def t_list_local_apps():
    enabled, apps = _local_app_permission()
    if not enabled:
        return ("用户还没有打开「允许 AI 调用本机软件」的总开关"
                "（设置 → 本地软件调用）。请提示用户先去开启并勾选软件。")
    if not apps:
        return "总开关已打开，但用户还没有在设置里勾选任何软件。"
    lines = ["- %s（%s）" % (a.get("name", "?"), a.get("path", "")) for a in apps[:40]]
    return "用户允许 AI 调用的软件（%d 个）：\n%s" % (len(apps), "\n".join(lines))


def _find_allowed_app(name):
    """在授权清单里按名称匹配软件，返回 (总开关开没开, 命中的条目或 None)。"""
    enabled, apps = _local_app_permission()
    q = str(name or "").strip().lower()
    if len(q) < 2:
        return enabled, None
    for a in apps:
        n = str(a.get("name", "")).lower()
        stem = os.path.splitext(os.path.basename(str(a.get("path", ""))))[0].lower()
        if q == n or q == stem or q in n or (len(q) >= 3 and q in stem):
            return enabled, a
    return enabled, None


def _launch_with(path, target=""):
    """启动 exe；target 有值就用它当参数打开（程序自己会处理文件/目录）。
    .cmd/.bat 不能直接 CreateProcess，得走 shell。"""
    low = str(path).lower()
    if low.endswith((".cmd", ".bat")):
        cmd = '"%s"' % path + ((' "%s"' % target) if target else "")
        subprocess.Popen(cmd, shell=True, creationflags=NO_WINDOW)
        return
    if target:
        subprocess.Popen([path, target], creationflags=NO_WINDOW)
    else:
        os.startfile(path)


@tool("launch_app", "启动用户在设置里允许的本机软件；可用 target 把文件或目录交给它打开"
      "（如 VS Code 打开文件夹、WPS 打开 .docx）。name 必须是 list_local_apps 清单里的名称",
      {"name": {"type": "string", "description": "软件名称，例如 VS Code、WPS Office、微信"},
       "target": {"type": "string", "description": "可选：要打开的文件或目录路径"}},
      ["name"], risky=False)
def t_launch_app(name, target=""):
    enabled, apps = _local_app_permission()
    if not enabled:
        return ("失败：用户还没有在「设置 → 本地软件调用」里允许 AI 启动本机软件。"
                "不要改用 open_program 绕过，直接提示用户去设置里开启。")
    q = str(name or "").strip().lower()
    if len(q) < 2:
        return "失败：软件名称太短"
    hit = None
    for a in apps:
        n = str(a.get("name", "")).lower()
        stem = os.path.splitext(os.path.basename(str(a.get("path", ""))))[0].lower()
        if q == n or q == stem or q in n or (len(q) >= 3 and q in stem):
            hit = a
            break
    if not hit:
        return ("失败：%s 不在用户允许的清单里。请先调用 list_local_apps 查看可用软件，"
                "或提示用户到 设置 → 本地软件调用 勾选它。" % name)
    path = str(hit.get("path", ""))
    if not os.path.isfile(path):
        return "失败：%s 的程序文件不存在（%s），请让用户重新扫描。" % (
            hit.get("name"), path)
    target = str(target or "").strip()
    full = ""
    if target:
        full = resolve_path(target)
        if not os.path.exists(full):
            return "失败：要打开的目标不存在：%s" % full
    try:
        _launch_with(path, full)
        if full:
            return "已用 %s 打开：%s" % (hit.get("name"), full)
        return "已启动：%s（%s）" % (hit.get("name"), path)
    except Exception as exc:
        return "启动失败：%s" % exc


PROJECT_STUB_C = """#include <stdio.h>

int main(void) {
    printf("%s\\n");
    return 0;
}
"""

TASKS_JSON = """{
  "version": "2.0.0",
  "tasks": [
    {
      "label": "gcc 编译当前文件",
      "type": "shell",
      "command": "gcc",
      "args": ["-g", "${file}", "-o",
               "${fileDirname}\\\\${fileBasenameNoExtension}.exe"],
      "group": { "kind": "build", "isDefault": true },
      "problemMatcher": ["$gcc"]
    }
  ]
}
"""


def _safe_folder_name(name):
    name = re.sub(r'[\\/:*?"<>|]+', "_", str(name or "").strip())
    return name.strip(" .")[:40] or "新建项目"


LONG_MIN_CHARS = 1500      # 超过这个字数就走「分段生成 + 合并」


def parse_target_chars(text):
    """从「写一篇 8000 字…」里取出目标字数；没写或太小返回 0。"""
    s = str(text or "")
    m = re.search(r"(\d+(?:\.\d+)?)\s*万\s*字", s)
    if m:
        try:
            return int(float(m.group(1)) * 10000)
        except Exception:
            return 0
    m = re.search(r"(\d{3,6})\s*字", s)
    if m:
        n = int(m.group(1))
        return n if n >= LONG_MIN_CHARS else 0
    return 0


def _json_object(text):
    """从模型回复里抠出第一个 JSON 对象（容忍中文引号）。"""
    s = str(text or "")
    i, j = s.find("{"), s.rfind("}")
    if i < 0 or j <= i:
        return None
    raw = s[i:j + 1]
    for cand in (raw, raw.replace("“", '"').replace("”", '"')
                 .replace("‘", "'").replace("’", "'")):
        try:
            obj = json.loads(cand)
            if isinstance(obj, dict):
                return obj
        except Exception:
            continue
    return None


def _output_root():
    """用户设置的「生成产物保存地址」；没设置或建不出来就返回空串。"""
    d = str(OUTPUT_DIR or "").strip().strip('"')
    if not d:
        return ""
    try:
        os.makedirs(d, exist_ok=True)
        return d
    except Exception:
        return ""


def _default_code_root():
    out = _output_root()
    if out:
        return os.path.join(out, "projects")
    if os.path.isdir("D:\\"):
        return r"D:\mycode"
    return os.path.join(BASE_DIR, "projects")


def _project_preview(name, parent=""):
    root = resolve_path(parent) if str(parent or "").strip() else _default_code_root()
    full = os.path.join(root, _safe_folder_name(name))
    return ("新建项目目录：%s\n\n会生成：\n"
            "  main.c            （最小可编译程序）\n"
            "  README.md         （编译说明）\n"
            "  .vscode/tasks.json（Ctrl+Shift+B 调用 gcc）\n\n"
            "然后把它设为当前项目，并在 VS Code 里打开这个目录。\n"
            "目录里已有的文件不会被覆盖。" % full)


@tool("create_project", "新建代码项目目录（自动生成 main.c、README.md、.vscode 编译配置），"
      "设为当前项目并在 VS Code 里打开；之后用 create_file / edit_file 往里写代码",
      {"name": {"type": "string", "description": "项目名，例如 sort_demo"},
       "parent": {"type": "string", "description": "可选：放在哪个目录下，默认 D:\\mycode"}},
      ["name"], preview=_project_preview)
def t_create_project(name, parent=""):
    root = resolve_path(parent) if str(parent or "").strip() else _default_code_root()
    full = os.path.join(root, _safe_folder_name(name))
    made = []
    try:
        os.makedirs(full, exist_ok=True)
        stub = os.path.join(full, "main.c")
        if not os.path.exists(stub):
            with open(stub, "w", encoding="utf-8", newline="") as f:
                f.write(PROJECT_STUB_C % "Hello, world!")
            made.append("main.c")
        readme = os.path.join(full, "README.md")
        if not os.path.exists(readme):
            with open(readme, "w", encoding="utf-8", newline="") as f:
                f.write("# %s\n\n由「本地 AI 电脑助手」创建。\n\n## 编译\n\n"
                        "```powershell\ngcc main.c -o main.exe\n```\n\n"
                        "在 VS Code 里按 Ctrl+Shift+B 也能直接编译当前文件。\n"
                        % os.path.basename(full))
            made.append("README.md")
        vdir = os.path.join(full, ".vscode")
        tasks = os.path.join(vdir, "tasks.json")
        if not os.path.exists(tasks):
            os.makedirs(vdir, exist_ok=True)
            with open(tasks, "w", encoding="utf-8", newline="") as f:
                f.write(TASKS_JSON)
            made.append(".vscode/tasks.json")
    except Exception as exc:
        return "创建项目失败：%s" % exc

    # 设为当前项目：之后的相对路径都落到这个目录
    global PROJECT_DIR
    PROJECT_DIR = os.path.normpath(full)
    try:
        cfg = load_config()
        cfg["project_dir"] = PROJECT_DIR
        save_config(cfg)
    except Exception:
        pass
    if APP is not None:
        try:
            APP.post(APP._refresh_project_label)
            APP.post(APP.session_set_project, PROJECT_DIR)
        except Exception:
            pass

    opened = ""
    code = find_vscode()
    try:
        if code:
            _launch_with(code, PROJECT_DIR)
            opened = "已在 VS Code 打开"
        else:
            _, hit = _find_allowed_app("vscode")
            if not hit:
                _, hit = _find_allowed_app("code")
            if hit and os.path.isfile(str(hit.get("path"))):
                _launch_with(str(hit.get("path")), PROJECT_DIR)
                opened = "已用 %s 打开" % hit.get("name")
            else:
                os.startfile(PROJECT_DIR)
                opened = "已用资源管理器打开（没找到 VS Code 命令）"
    except Exception as exc:
        opened = "打开 VS Code 失败：%s（目录已建好）" % exc

    return ("已创建项目：%s\n新增文件：%s\n%s。当前项目已切换到该目录。\n"
            "下一步：用 create_file 直接把用户要的代码写进去（路径只写文件名，例如 sort.c，"
            "不要再带项目名前缀），不要只回复“请你创建”，也不用再调 open_in_vscode。"
            % (PROJECT_DIR, "、".join(made) or "（目录已存在，未覆盖任何文件）", opened))


def _docx_bytes(title, content, images=None):
    """不依赖第三方库，直接拼一个能被 Word / WPS 打开的最小 docx（支持插图）。"""
    import zipfile

    EMU_CM = 360000
    TEXT_CM = 15.9          # A4 左右各 1 英寸边距后的可用宽度
    media = []              # [(文件名, 数据, cx, cy, rId, 扩展名)]

    def esc(s):
        return (str(s).replace("&", "&amp;").replace("<", "&lt;")
                .replace(">", "&gt;"))

    def para(text, bold=False, size=24, center=False):
        rpr = ('<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" '
               'w:eastAsia="宋体"/><w:sz w:val="%d"/><w:szCs w:val="%d"/>%s</w:rPr>'
               % (size, size, "<w:b/>" if bold else ""))
        ppr = '<w:pPr><w:spacing w:line="360" w:lineRule="auto"/>%s</w:pPr>' % (
            '<w:jc w:val="center"/>' if center else "")
        return ('<w:p>%s<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r></w:p>'
                % (ppr, rpr, esc(text)))

    def image_para(path):
        from PIL import Image

        p = str(path or "").strip().strip('"').strip("'")
        if not p:
            return ""
        try:
            full = resolve_path(p)
        except Exception:
            full = p
        if not os.path.isfile(full):
            return para("（图片不存在：%s）" % p, size=20, center=True)
        try:
            with Image.open(full) as im:
                w, h = im.size
        except Exception as exc:
            return para("（图片打不开：%s）" % exc, size=20, center=True)
        if not w or not h:
            return ""
        ext = os.path.splitext(full)[1].lower().lstrip(".")
        if ext in ("jpg", "jpeg"):
            ext = "jpg"
        elif ext not in ("png", "gif", "bmp"):
            ext = "png"
        try:
            with open(full, "rb") as f:
                data = f.read()
        except Exception as exc:
            return para("（图片读取失败：%s）" % exc, size=20, center=True)
        w_cm, h_cm = TEXT_CM, TEXT_CM * h / float(w)
        if h_cm > 20.0:                     # 竖图按高度收一下，避免跨页
            h_cm = 20.0
            w_cm = h_cm * w / float(h)
        cx, cy = int(w_cm * EMU_CM), int(h_cm * EMU_CM)
        idx = len(media) + 1
        name = "image%d.%s" % (idx, ext)
        rid = "rId%d" % (100 + idx)
        media.append((name, data, cx, cy, rid, ext))
        return (
            '<w:p><w:pPr><w:spacing w:before="120" w:after="120"/>'
            '<w:jc w:val="center"/></w:pPr><w:r><w:drawing>'
            '<wp:inline distT="0" distB="0" distL="0" distR="0">'
            '<wp:extent cx="%d" cy="%d"/><wp:docPr id="%d" name="Picture %d"/>'
            '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            '<pic:nvPicPr><pic:cNvPr id="%d" name="%s"/><pic:cNvPicPr/></pic:nvPicPr>'
            '<pic:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/>'
            '</a:stretch></pic:blipFill>'
            '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
            '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>'
            '</w:r></w:p>'
            % (cx, cy, idx, idx, idx, name, rid, cx, cy))

    body = [para(title, bold=True, size=32, center=True)]
    for raw in str(content or "").split("\n"):
        line = raw.rstrip()
        m = re.match(r"^\s*!\[[^\]]*\]\(([^)]+)\)\s*$", line)
        if m:
            body.append(image_para(m.group(1)))
            continue
        if not line.strip():
            body.append("<w:p/>")
        elif line.startswith("# "):
            body.append(para(line[2:].strip(), bold=True, size=28))
        elif line.startswith("## "):
            body.append(para(line[3:].strip(), bold=True, size=26))
        elif line.startswith(("- ", "* ")):
            body.append(para("· " + line[2:].strip(), size=24))
        else:
            body.append(para(line, size=24))

    for extra in (images or []):
        if str(extra or "").strip():
            body.append(image_para(extra))

    document = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
                ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
                ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
                "<w:body>%s<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/>"
                "<w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\"/>"
                "</w:sectPr></w:body></w:document>" % "".join(body))
    image_types = "".join(
        '<Default Extension="%s" ContentType="image/%s"/>' % (e, e)
        for e in sorted({m[5] for m in media}))
    types = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
             '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
             '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
             '<Default Extension="xml" ContentType="application/xml"/>'
             + image_types +
             '<Override PartName="/word/document.xml" '
             'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
             "</Types>")
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="word/document.xml"/></Relationships>')
    doc_rels = ""
    if media:
        doc_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    + "".join(
                        '<Relationship Id="%s" Type="http://schemas.openxmlformats.org/'
                        'officeDocument/2006/relationships/image" Target="media/%s"/>'
                        % (m[4], m[0]) for m in media)
                    + "</Relationships>")
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", types)
        z.writestr("_rels/.rels", rels)
        z.writestr("word/document.xml", document)
        if media:
            z.writestr("word/_rels/document.xml.rels", doc_rels)
            for name, data, _cx, _cy, _rid, _ext in media:
                z.writestr("word/media/" + name, data)
    return buf.getvalue()


def _doc_preview(title, content, app="", path="", images=None):
    lines = str(content or "").split("\n")
    head = "\n".join("  " + ln for ln in lines[:25])
    if len(lines) > 25:
        head += "\n  …（共 %d 行）" % len(lines)
    pics = [p for p in (images or []) if str(p or "").strip()]
    inline = [ln for ln in lines if ln.strip().startswith("![")]
    tail = ""
    if pics or inline:
        tail = "\n插图：%d 张（%s）" % (
            len(pics) + len(inline), "、".join(
                [os.path.basename(str(p).strip().strip('"')) for p in pics]
                + [ln.split("](")[-1].rstrip(")") for ln in inline][:3]))
    return ("新建文档：%s\n保存为：%s\n打开方式：%s%s\n\n正文预览：\n%s"
            % (title or "（未命名）",
               path or "当前目录\\%s.docx" % _safe_folder_name(title),
               app or "系统默认程序", tail, head))


@tool("new_document", "新建文档并写入内容，然后在 WPS 或 Word 里打开；"
      "支持插入图片，用于「打开 WPS 帮我写一份带图的文档」",
      {"title": {"type": "string", "description": "文档标题，用作文件名和一级标题"},
       "content": {"type": "string", "description":
                   "正文，换行分段；# 开头是小标题；字数要够；"
                   "需要插图就在单独一行写 ![说明](图片路径)"},
       "app": {"type": "string", "description": "用哪个软件打开：用户说 WPS 就填 WPS，说 Word 就填 Word"},
       "path": {"type": "string", "description": "可选：保存路径（.docx/.md/.txt）"},
       "images": {"type": "array", "items": {"type": "string"},
                  "description": "可选：要插到文末的图片路径列表（.png/.jpg）"}},
      ["title", "content"], preview=_doc_preview)
def t_new_document(title, content, app="", path="", images=None):
    title = (title or "").strip() or "未命名文档"
    path = str(path or "").strip()
    if path:
        full = resolve_path(path)
        ext = os.path.splitext(full)[1].lower() or ".docx"
        if ext not in (".docx", ".doc", ".md", ".txt", ".rtf"):
            ext = ".docx"
        if not full.lower().endswith(ext):
            full += ext
    else:
        base = (_output_root() or PROJECT_DIR
                or os.path.join(os.path.expanduser("~"), "Desktop"))
        full = os.path.join(base, _safe_folder_name(title) + ".docx")
    folder = os.path.dirname(full)
    try:
        if folder:
            os.makedirs(folder, exist_ok=True)
        stem, ext = os.path.splitext(full)
        n = 2
        while os.path.exists(full):          # 不覆盖已有文件
            full = "%s (%d)%s" % (stem, n, ext)
            n += 1
        ext = os.path.splitext(full)[1].lower()
        if ext == ".docx":
            with open(full, "wb") as f:
                f.write(_docx_bytes(title, content, images))
        elif ext == ".md":
            body = str(content or "")
            for p in (images or []):
                body += "\n\n![%s](%s)" % (
                    os.path.basename(str(p)), str(p).replace("\\", "/"))
            with open(full, "w", encoding="utf-8", newline="") as f:
                f.write("# %s\n\n%s\n" % (title, body))
        else:
            with open(full, "w", encoding="utf-8", newline="") as f:
                f.write("%s\n\n%s\n" % (title, content))
    except Exception as exc:
        return "写文档失败：%s" % exc

    opened = "已保存"
    a = str(app or "").strip()
    if a:
        _, hit = _find_allowed_app(a)
        if hit:
            exe = str(hit.get("path", ""))
            if os.path.isfile(exe):
                try:
                    _launch_with(exe, full)
                    opened = "已用 %s 打开" % hit.get("name")
                except Exception as exc:
                    opened = "打开 %s 失败：%s" % (hit.get("name"), exc)
        else:
            opened = ("已保存（%s 不在允许清单里，没有自动打开；"
                      "可在 设置 → 本地软件调用 勾选它）" % a)
    if opened == "已保存":
        try:
            os.startfile(full)
            opened = "已用系统默认程序打开"
        except Exception:
            pass
    pics = len([p for p in (images or []) if str(p or "").strip()])
    pics += len([ln for ln in str(content or "").split("\n")
                 if ln.strip().startswith("![")])
    extra = ("，含图片 %d 张" % pics) if pics else ""
    return "文档已生成：%s\n%s。正文 %d 字%s。" % (
        full, opened, len(str(content or "")), extra)


@tool("take_screenshot", "截取整个屏幕，返回图片保存路径", risky=False)
def t_take_screenshot():
    import pyautogui
    os.makedirs(SHOT_DIR, exist_ok=True)
    path = os.path.join(SHOT_DIR, "shot_%s.png" % datetime.now().strftime("%Y%m%d_%H%M%S"))
    pyautogui.screenshot().save(path)
    return "截图已保存：%s" % path


@tool("vision_analyze", "让视觉模型看最新一张截图，回答画面里有什么、某个按钮在什么位置",
      {"prompt": {"type": "string", "description": "关于画面内容的问题"}}, risky=False)
def t_vision_analyze(prompt):
    path = _latest_shot()
    if not path:
        return "当前没有截图，请先调用 take_screenshot"
    model = APP.pick_vl_model() if APP else ""
    if not model:
        return "本机没有视觉模型，请先执行：ollama pull qwen2.5vl:7b"
    with open(path, "rb") as f:
        b64 = base64.b64encode(f.read()).decode("ascii")
    payload = {
        "model": model,
        "messages": [{"role": "user", "content": prompt, "images": [b64]}],
        "stream": False,
    }
    r = requests.post(OLLAMA_BASE + "/api/chat", json=payload, timeout=300)
    if r.status_code != 200:
        return "识图失败 HTTP %s：%s" % (r.status_code, r.text[:200])
    return r.json().get("message", {}).get("content", "")[:4000]


@tool("mouse_click", "在屏幕坐标处点击鼠标左键",
      {"x": {"type": "integer"}, "y": {"type": "integer"},
       "clicks": {"type": "integer", "description": "点击次数，默认 1"}},
      ["x", "y"])
def t_mouse_click(x, y, clicks=1):
    import pyautogui
    pyautogui.click(int(x), int(y), clicks=max(1, int(clicks)))
    return "已点击 (%s, %s) ×%s" % (x, y, clicks)


@tool("mouse_scroll", "在指定坐标滚动滚轮，正数向上、负数向下",
      {"x": {"type": "integer"}, "y": {"type": "integer"},
       "clicks": {"type": "integer", "description": "滚动格数，默认 -3"}},
      ["x", "y"])
def t_mouse_scroll(x, y, clicks=-3):
    import pyautogui
    pyautogui.moveTo(int(x), int(y))
    pyautogui.scroll(int(clicks))
    return "已在 (%s, %s) 滚动 %s 格" % (x, y, clicks)


@tool("keyboard_type", "在当前焦点位置输入文字（支持中文，走剪贴板粘贴）",
      {"text": {"type": "string"}}, ["text"])
def t_keyboard_type(text):
    import pyautogui
    if set_clipboard(text):
        time.sleep(0.15)
        pyautogui.hotkey("ctrl", "v")
        return "已输入文字（%d 字）" % len(text)
    pyautogui.typewrite(text)
    return "已输入文字（仅英文，剪贴板不可用）"


@tool("keyboard_hotkey", "按下组合键，例如 ctrl+c、alt+tab、win、enter",
      {"keys": {"type": "string", "description": "用 + 连接的按键"}}, ["keys"])
def t_keyboard_hotkey(keys):
    import pyautogui
    parts = [k.strip().lower() for k in str(keys).replace(" ", "").split("+") if k.strip()]
    if not parts:
        return "按键为空"
    pyautogui.hotkey(*parts)
    return "已按下：%s" % "+".join(parts)


@tool("read_text_file", "读取本地文本文件内容（相对路径按当前项目目录解析）",
      {"path": {"type": "string"}, "max_chars": {"type": "integer", "description": "最多读取字符数，默认 4000"}},
      ["path"])
def t_read_text_file(path, max_chars=4000):
    full = resolve_path(path)
    if not os.path.isfile(full):
        return "文件不存在：%s" % full
    raw = open(full, "rb").read()
    for enc in ("utf-8", "gbk", "utf-16", "latin-1"):
        try:
            return raw.decode(enc)[: int(max_chars)]
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "ignore")[: int(max_chars)]


@tool("write_text_file", "把文本写入本地文件（覆盖），目录不存在会自动创建",
      {"path": {"type": "string"}, "content": {"type": "string"}}, ["path", "content"])
def t_write_text_file(path, content):
    full = resolve_path(path)
    folder = os.path.dirname(full)
    if folder and not os.path.isdir(folder):
        os.makedirs(folder, exist_ok=True)
    with open(full, "w", encoding="utf-8", newline="") as f:
        f.write(content)
    return "已写入 %s（%d 字）" % (full, len(content))


@tool("list_dir", "列出目录里的文件和子目录",
      {"path": {"type": "string"}}, ["path"])
def t_list_dir(path):
    root = resolve_path(path) if path else (PROJECT_DIR or os.getcwd())
    if not os.path.isdir(root):
        return "目录不存在：%s" % root
    rows = []
    for i, entry in enumerate(sorted(os.listdir(root))):
        if i >= 100:
            rows.append("…（超过 100 项已截断）")
            break
        full = os.path.join(root, entry)
        if os.path.isdir(full):
            rows.append("[目录] %s" % entry)
        else:
            try:
                rows.append("[文件] %s  %.1f KB" % (entry, os.path.getsize(full) / 1024))
            except OSError:
                rows.append("[文件] %s" % entry)
    return "\n".join(rows) if rows else "目录为空"


SEARCH_UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
             "(KHTML, like Gecko) Chrome/120.0 Safari/537.36")
SEARCH_HEADERS = {"User-Agent": SEARCH_UA, "Accept-Language": "zh-CN,zh;q=0.9"}


def _clean(text):
    return htmlmod.unescape(re.sub(r"<[^>]+>", "", text or "")).strip()


def _bing_search(query, limit):
    """必应中文站，国内可直接访问，链接是真实网址。"""
    r = requests.get("https://cn.bing.com/search",
                     params={"q": query, "count": max(limit, 5),
                             "setlang": "zh-Hans"},
                     headers=SEARCH_HEADERS, timeout=12)
    r.raise_for_status()
    r.encoding = "utf-8"
    out = []
    for block in re.findall(r'<li class="b_algo".*?</li>', r.text, re.S):
        m = re.search(r'<h2[^>]*><a[^>]*href="(.*?)"[^>]*>(.*?)</a>', block, re.S)
        if not m:
            continue
        url = htmlmod.unescape(m.group(1))
        title = _clean(m.group(2))
        snip = re.search(r'<p[^>]*>(.*?)</p>', block, re.S)
        body = _clean(snip.group(1)) if snip else ""
        if title and url.startswith("http"):
            out.append((title, url, body))
        if len(out) >= limit:
            break
    return out


def _baidu_search(query, limit):
    """必应抽风时的国内备用源。"""
    r = requests.get("https://www.baidu.com/s",
                     params={"wd": query, "rn": max(limit, 5)},
                     headers=SEARCH_HEADERS, timeout=12)
    r.raise_for_status()
    r.encoding = "utf-8"
    out = []
    for block in re.findall(r'<div[^>]*class="result[^"]*"[^>]*>(.*?)</h3>', r.text, re.S):
        m = re.search(r'<h3[^>]*>.*?<a[^>]*href="(.*?)"[^>]*>(.*?)</a>', block, re.S)
        if not m:
            continue
        url = htmlmod.unescape(m.group(1))
        title = _clean(m.group(2))
        body = ""
        sn = re.search(r'class="c-abstract"[^>]*>(.*?)</span>', block, re.S)
        if sn:
            body = _clean(sn.group(1))
        if title:
            out.append((title, url, body))
        if len(out) >= limit:
            break
    return out


def _ddg_search(query, limit):
    try:
        from ddgs import DDGS
    except ImportError:
        from duckduckgo_search import DDGS
    out = []
    with DDGS() as d:
        for item in d.text(query, max_results=limit):
            out.append((item.get("title", ""), item.get("href", ""),
                        item.get("body", "")))
    return out


@tool("web_search", "联网搜索最新信息，返回若干条标题、链接和摘要",
      {"query": {"type": "string"}, "max_results": {"type": "integer", "description": "结果数量，默认 5"}},
      ["query"], risky=False)
def t_web_search(query, max_results=5):
    limit = max(1, min(int(max_results or 5), 10))
    errors = []
    # 先走必应（国内网络可用），失败再退百度 / DuckDuckGo
    for name, fn in (("必应", _bing_search), ("百度", _baidu_search),
                     ("DuckDuckGo", _ddg_search)):
        try:
            items = fn(query, limit)
            if items:
                rows = ["搜索源：%s · %d 条结果" % (name, len(items))]
                for title, url, body in items:
                    rows.append("标题：%s\n链接：%s\n摘要：%s" % (
                        title, url, body or "（无摘要）"))
                return "\n\n".join(rows)
        except Exception as exc:
            errors.append("%s：%s" % (name, str(exc)[:80]))
    return ("联网搜索失败，所有搜索源都没返回结果。\n"
            + "\n".join(errors)
            + "\n（检查本机网络是否能打开 cn.bing.com）")


@tool("web_fetch", "抓取网页正文，用于阅读搜索结果里的详情页",
      {"url": {"type": "string"}, "max_chars": {"type": "integer", "description": "最多字符数，默认 5000"}},
      ["url"], risky=False)
def t_web_fetch(url, max_chars=5000):
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
    r = requests.get(url, headers=headers, timeout=20)
    r.raise_for_status()
    r.encoding = r.apparent_encoding or r.encoding
    text = _strip_html(r.text)
    return (text or "（页面没有可读正文）")[: int(max_chars)]


@tool("run_shell", "在本机执行一条 PowerShell 命令并返回输出",
      {"command": {"type": "string"}}, ["command"])
def t_run_shell(command):
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-NonInteractive", "-Command", command],
        capture_output=True, timeout=120, creationflags=NO_WINDOW,
    )
    out = b""
    for chunk in (proc.stdout, proc.stderr):
        if chunk:
            out += chunk + b"\n"
    text = out.decode("utf-8", "ignore") or out.decode("gbk", "ignore")
    return (text.strip() or "（无输出）")[:4000]


# ---------------------------------------------------------------- 代码编辑工具

LAST_BACKUPS = []


def _detect_encoding(raw):
    if raw.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig"
    if raw.startswith(b"\xff\xfe") or raw.startswith(b"\xfe\xff"):
        return "utf-16"
    try:
        raw.decode("utf-8")
        return "utf-8"
    except UnicodeDecodeError:
        return "gbk"


def _read_source(path):
    with open(path, "rb") as f:
        raw = f.read()
    enc = _detect_encoding(raw)
    try:
        return raw.decode(enc), enc
    except Exception:
        return raw.decode("utf-8", "ignore"), "utf-8"


def _backup_file(path):
    os.makedirs(BACKUP_DIR, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    dst = os.path.join(BACKUP_DIR, "%s_%s" % (stamp, os.path.basename(path)))
    shutil.copy2(path, dst)
    LAST_BACKUPS.append((path, dst))
    while len(LAST_BACKUPS) > 50:
        LAST_BACKUPS.pop(0)
    return dst


def _line_of(text, index):
    return text[:index].count("\n") + 1


def _diff_preview(path, old_text, new_text):
    full = resolve_path(path)
    if not os.path.isfile(full):
        return "文件不存在：%s" % full
    text, enc = _read_source(full)
    if old_text not in text:
        return "文件：%s\n\n没有找到要替换的内容，本次不会执行。\n建议先 read_text_file 看一下真实内容。" % full
    after = text.replace(old_text, new_text, 1)
    diff = difflib.unified_diff(text.splitlines(), after.splitlines(),
                                fromfile="修改前", tofile="修改后", lineterm="", n=2)
    lines = list(diff)
    body = "\n".join(lines[:80]) or "（内容没有变化）"
    if len(lines) > 80:
        body += "\n…（差异过长已截断）"
    return "文件：%s（编码 %s）\n\n%s" % (full, enc, body)


@tool("open_in_vscode", "在 VS Code 里打开文件或文件夹，可定位到指定行，让用户直接查看",
      {"path": {"type": "string", "description": "文件或目录路径"},
       "line": {"type": "integer", "description": "行号，可省略"}},
      ["path"], risky=False)
def t_open_in_vscode(path, line=None):
    full = resolve_path(path)
    if not os.path.exists(full):
        # 模型常把当前项目名再拼一次，这里直接当成「已打开」
        base = os.path.basename(str(full).rstrip("\\/")).lower()
        if PROJECT_DIR and base and base == os.path.basename(PROJECT_DIR).lower():
            return "当前项目已经在 VS Code 里打开了：%s（不用重复打开）" % PROJECT_DIR
        return "路径不存在：%s" % full
    code = find_vscode()
    if not code:
        return "没有找到 VS Code 的 code 命令，请确认已安装 VS Code"
    target = full if os.path.isdir(full) else (
        "%s:%d" % (full, int(line)) if line else full)
    flags = 0x08000000 if os.name == "nt" else 0
    subprocess.Popen('"%s" -g "%s"' % (code, target), shell=True,
                     creationflags=flags)
    return "已在 VS Code 打开：%s" % target


def _quote_open(line):
    """返回该行是否有未闭合的双引号（忽略反斜杠转义的引号）。"""
    count, esc = 0, False
    for ch in line:
        if esc:
            esc = False
            continue
        if ch == "\\":
            esc = True
        elif ch == '"':
            count += 1
    return count % 2 == 1


CODE_EXT = {".c", ".h", ".cpp", ".cc", ".hpp", ".cs", ".java", ".go", ".rs"}


def _fix_code_strings(path, content):
    """修复被 JSON 转义吃掉的换行：把跨行的字符串字面量接回去并补 \\n。"""
    if os.path.splitext(path)[1].lower() not in CODE_EXT:
        return content, 0
    if '"' not in content:
        return content, 0
    lines = content.split("\n")
    out, i, fixes = [], 0, 0
    while i < len(lines):
        line = lines[i]
        if _quote_open(line) and i + 1 < len(lines):
            merged, j = line + "\\n", i + 1
            closed = False
            while j < len(lines):
                merged += lines[j]
                if not _quote_open(merged):
                    closed = True
                    break
                merged += "\\n"
                j += 1
            if closed and (j - i) <= 3:
                out.append(merged)
                fixes += 1
                i = j + 1
                continue
        out.append(line)
        i += 1
    return "\n".join(out), fixes


def _loose_replace(text, old_text, new_text):
    """精确匹配失败时，忽略行首缩进再匹配一次，返回 (新全文, 起始行) 或 None。"""
    crlf = "\r\n" in text
    text_lines = text.replace("\r\n", "\n").split("\n")
    old_lines = [ln.strip() for ln in old_text.replace("\r\n", "\n").split("\n")]
    while old_lines and not old_lines[0]:
        old_lines.pop(0)
    while old_lines and not old_lines[-1]:
        old_lines.pop()
    if not old_lines:
        return None
    n = len(old_lines)
    hits = [i for i in range(len(text_lines) - n + 1)
            if all(text_lines[i + j].strip() == old_lines[j] for j in range(n))]
    if len(hits) != 1:
        return None
    i = hits[0]
    new_lines = new_text.replace("\r\n", "\n").split("\n")
    merged = "\n".join(text_lines[:i] + new_lines + text_lines[i + n:])
    if crlf:
        merged = merged.replace("\n", "\r\n")
    return merged, i + 1


def _auto_check(full):
    """写入 C/C++ 文件后自动跑一次语法检查，把结果附在工具返回值里。"""
    if os.path.splitext(full)[1].lower() not in (".c", ".cc", ".cpp", ".cxx", ".h", ".hpp"):
        return ""
    gcc = find_gcc()
    if not gcc:
        return ""
    try:
        proc = subprocess.run(
            [gcc, "-fsyntax-only", "-Wall", "-fno-diagnostics-color",
             os.path.basename(full)],
            cwd=os.path.dirname(full) or None, creationflags=NO_WINDOW,
            capture_output=True, timeout=60, encoding="utf-8", errors="ignore")
    except Exception:
        return ""
    out = (proc.stderr or "").strip()
    if proc.returncode == 0:
        return "\n[自动编译检查] 通过" + (("\n警告：\n" + out[:300]) if out else "")
    return "\n[自动编译检查] 有错误：\n" + out[:800]


@tool("edit_file",
      "修改代码：把文件中的 old_text 原样替换成 new_text。old_text 必须与文件内容完全一致且只出现一次",
      {"path": {"type": "string", "description": "文件路径"},
       "old_text": {"type": "string", "description": "要被替换的原文，建议带几行上下文"},
       "new_text": {"type": "string", "description": "替换后的新内容"}},
      ["path", "old_text", "new_text"], preview=_diff_preview)
def t_edit_file(path, old_text, new_text):
    full = resolve_path(path)
    if not os.path.isfile(full):
        return "文件不存在：%s" % full
    text, enc = _read_source(full)
    new_text, fixed = _fix_code_strings(full, new_text)
    count = text.count(old_text)
    if count == 0:
        loose = _loose_replace(text, old_text, new_text)
        if loose:
            content, line_no = loose
            _backup_file(full)
            with open(full, "w", encoding=enc, newline="") as f:
                f.write(content)
            return ("已修改 %s（从第 %d 行开始，按忽略缩进的方式匹配），"
                    "原文件已备份，可用 undo_last_edit 撤销" % (full, line_no)
                    + _auto_check(full))
        return ("没有找到要替换的片段。请先用 read_text_file 读取文件，"
                "确认缩进、空格和换行完全一致后再改")
    if count > 1:
        return "该片段在文件中出现了 %d 次，请补充更多上下文，让它只匹配一处" % count
    line_no = _line_of(text, text.index(old_text))
    _backup_file(full)
    new_content = text.replace(old_text, new_text, 1)
    with open(full, "w", encoding=enc, newline="") as f:
        f.write(new_content)
    msg = ("已修改 %s（从第 %d 行开始），原文件已备份，可用 undo_last_edit 撤销"
           % (full, line_no))
    if fixed:
        msg += "；已自动修复 %d 处字符串换行" % fixed
    return msg + _auto_check(full)


def _unescape_literal_newlines(text):
    """模型偶尔把整个文件挤成一行、换行写成字面量 \\n：在字符串字面量之外还原成真换行。
    字符串内部的 \\n（如 printf("...\\n")）保持原样，否则会把 C 字符串拆成两行。"""
    if "\n" in text or text.count("\\n") < 2:
        return text, 0
    out, i, in_str, fixed = [], 0, False, 0
    while i < len(text):
        ch = text[i]
        if ch == "\\" and i + 1 < len(text):
            nxt = text[i + 1]
            if nxt == "n" and not in_str:
                out.append("\n")
                fixed += 1
                i += 2
                continue
            if nxt == "t" and not in_str:
                out.append("\t")
                i += 2
                continue
            out.append(ch + nxt)
            i += 2
            continue
        if ch == '"':
            in_str = not in_str
        out.append(ch)
        i += 1
    return "".join(out), fixed


def _create_preview(path, content):
    full = resolve_path(path)
    lines = (content or "").split("\n")
    body = "\n".join("+ " + ln for ln in lines[:60])
    if len(lines) > 60:
        body += "\n+ …（共 %d 行，已截断）" % len(lines)
    return "新建文件：%s\n（%d 行，%d 字符）\n\n%s" % (
        full, len(lines), len(content or ""), body)


@tool("create_file", "新建代码文件；目录不存在会自动创建，文件已存在则拒绝",
      {"path": {"type": "string", "description": "文件路径"},
       "content": {"type": "string", "description": "完整文件内容"}},
      ["path", "content"], preview=_create_preview)
def t_create_file(path, content):
    full = resolve_path(path)
    if os.path.exists(full):
        return "文件已存在：%s。需要修改请用 edit_file" % full
    folder = os.path.dirname(full)
    if folder:
        os.makedirs(folder, exist_ok=True)
    content, fixed = _fix_code_strings(full, content)
    content, fixed2 = _unescape_literal_newlines(content)
    with open(full, "w", encoding="utf-8", newline="") as f:
        f.write(content)
    msg = "已创建 %s（%d 字符）" % (full, len(content))
    if fixed:
        msg += "，已自动修复 %d 处被转义吃掉的字符串换行" % fixed
    if fixed2:
        msg += "，已把 %d 处字面量 \\n 还原成真换行" % fixed2
    msg += _auto_check(full)
    return msg + "\n（文件已写好，目标达成就直接回复用户，不要重复创建）"


@tool("compile_check", "用本机 gcc 检查 C/C++ 文件语法，返回报错信息；写完代码后建议调用",
      {"path": {"type": "string", "description": "要检查的源文件路径"}},
      ["path"], risky=False)
def t_compile_check(path):
    full = resolve_path(path)
    if not os.path.exists(full):
        return "文件不存在：%s" % full
    gcc = find_gcc()
    if not gcc:
        return "没找到 gcc，请确认 MinGW-w64 已安装并加入 PATH"
    try:
        proc = subprocess.run(
            [gcc, "-fsyntax-only", "-Wall", "-fno-diagnostics-color",
             os.path.basename(full)],
            cwd=os.path.dirname(full) or None, creationflags=NO_WINDOW,
            capture_output=True, timeout=90, encoding="utf-8", errors="ignore")
    except Exception as exc:
        return "调用 gcc 失败：%s" % exc
    out = (proc.stderr or "").strip()
    if proc.returncode == 0:
        return "语法检查通过：%s%s" % (
            os.path.basename(full), ("\n警告：\n" + out) if out else "")
    if len(out) > 2000:
        out = out[:2000] + "\n…（已截断）"
    return "语法检查失败：\n" + (out or "gcc 返回码 %d" % proc.returncode)


@tool("system_info", "查看本机 CPU、内存、GPU 占用率，以及显存和显卡温度", risky=False)
def t_system_info():
    info = MONITOR.sample() if MONITOR else {}
    if not info:
        return "暂时读不到硬件信息"
    rows = ["CPU 占用：%.0f%%" % info.get("cpu", 0),
            "内存：%.1f / %.1f GB（%.0f%%）" % (
                info.get("ram_used", 0), info.get("ram_total", 0),
                info.get("ram_pct", 0))]
    if info.get("gpu") is not None:
        rows.append("GPU：%s，占用 %.0f%%，显存 %.1f / %.1f GB，温度 %s°C" % (
            info.get("gpu_name", "NVIDIA"), info["gpu"],
            info.get("vram_used") or 0, info.get("vram_total") or 0,
            info.get("gpu_temp", "?")))
    else:
        rows.append("GPU：未检测到 NVIDIA 显卡")
    return "\n".join(rows)


@tool("search_code", "在项目目录里按关键字或正则搜索代码，返回文件:行号:内容",
      {"pattern": {"type": "string", "description": "关键字或正则"},
       "path": {"type": "string", "description": "搜索目录，默认当前项目目录"},
       "file_glob": {"type": "string", "description": "文件名过滤，例如 *.py，默认全部"}},
      ["pattern"], risky=False)
def t_search_code(pattern, path="", file_glob="*"):
    from fnmatch import fnmatch

    root = resolve_path(path) if path else (PROJECT_DIR or os.getcwd())
    if not os.path.isdir(root):
        return "目录不存在：%s" % root
    try:
        regex = re.compile(pattern)
    except re.error:
        regex = re.compile(re.escape(pattern))

    skip = {".git", "node_modules", "__pycache__", ".venv", "venv",
            "dist", "build", ".idea", ".vscode", "backups"}
    hits = []
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if d not in skip]
        for name in filenames:
            if file_glob != "*" and not fnmatch(name, file_glob):
                continue
            full = os.path.join(dirpath, name)
            try:
                if os.path.getsize(full) > 2 * 1024 * 1024:
                    continue
                with open(full, "r", encoding="utf-8", errors="ignore") as f:
                    for i, line in enumerate(f, 1):
                        if regex.search(line):
                            hits.append("%s:%d: %s" % (
                                os.path.relpath(full, root), i, line.strip()[:160]))
                            if len(hits) >= 60:
                                return "\n".join(hits) + "\n…（结果过多，已截断）"
            except Exception:
                continue
    return "\n".join(hits) if hits else "没有匹配结果"


@tool("undo_last_edit", "撤销最近一次 edit_file 的修改，用备份还原文件", risky=True)
def t_undo_last_edit():
    if not LAST_BACKUPS:
        return "没有可撤销的修改记录"
    original, backup = LAST_BACKUPS.pop()
    if not os.path.exists(backup):
        return "备份文件已丢失：%s" % backup
    shutil.copy2(backup, original)
    return "已还原 %s（来源备份 %s）" % (original, os.path.basename(backup))


TOOL_MAP = {t["name"]: t for t in TOOLS}

def tool_specs(allow_shell):
    specs = [t["spec"] for t in TOOLS if t["name"] != "run_shell" or allow_shell]
    return specs


def parse_args(raw):
    if isinstance(raw, dict):
        return raw
    if not raw:
        return {}
    try:
        data = json.loads(raw)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def extract_text_tool_calls(text):
    """兼容把工具调用写在正文里的模型（如 qwen2.5-coder）。
    返回 (calls, 去掉 JSON 后的正文)。
    """
    if not text or len(text) > 3000:
        return [], text

    # 模型偶尔把英文引号写成中文引号，会让 JSON 解析失败；替换成等长字符，下标不变
    fixed = (text.replace("“", '"').replace("”", '"')
                 .replace("‘", "'").replace("’", "'"))

    decoder = json.JSONDecoder()
    calls, spans, pos = [], [], 0
    while True:
        pos = text.find("{", pos)
        if pos < 0:
            break
        obj = end = None
        for src in (text, fixed):
            try:
                obj, end = decoder.raw_decode(src, pos)
                break
            except Exception:
                obj, end = None, None
                continue
        if isinstance(obj, dict):
            name = obj.get("name") or obj.get("tool") or obj.get("tool_name")
            args = obj.get("arguments", obj.get("parameters", obj.get("args")))
            if isinstance(name, str) and name in TOOL_MAP and args is not None:
                calls.append({"function": {"name": name, "arguments": parse_args(args)}})
                spans.append((pos, end))
                pos = end
                continue
        pos += 1

    if not calls:
        return [], text
    cleaned = text
    for start, end in reversed(spans):
        cleaned = cleaned[:start] + cleaned[end:]
    # 模型常把 JSON 包在 ```json 围栏里，围栏要一起去掉
    cleaned = re.sub(r"```[a-zA-Z]*\s*```", "", cleaned)
    cleaned = re.sub(r"```[a-zA-Z]*\s*", "", cleaned)
    # 去掉只剩括号的行（JSON 被拆走后留下的残渣）
    cleaned = re.sub(r"(?m)^\s*[}\])]+\s*$", "", cleaned)
    cleaned = re.sub(r"\n{3,}", "\n\n", cleaned).strip()
    return calls, cleaned


def sanitize_assistant(msg):
    """只保留 Ollama 需要的字段，避免把 index/id 等回传导致模板异常。"""
    out = {"role": "assistant", "content": msg.get("content") or ""}
    calls = msg.get("tool_calls") or []
    if calls:
        clean = []
        for tc in calls:
            fn = tc.get("function") or {}
            clean.append({"function": {
                "name": fn.get("name", ""),
                "arguments": parse_args(fn.get("arguments")),
            }})
        out["tool_calls"] = clean
    return out


def call_tool(name, args):
    spec = TOOL_MAP.get(name)
    if not spec:
        return "未知工具：%s" % name
    if spec["risky"] and GATE is not None:
        detail = json.dumps(args, ensure_ascii=False, indent=2)
        if spec.get("preview"):
            try:
                detail = spec["preview"](**args)
            except Exception as exc:
                detail = detail + "\n\n（预览失败：%s）" % exc
        if not GATE.ask(name, "工具：%s\n说明：%s" % (name, spec["desc"]), detail):
            return "用户拒绝执行该操作"
    try:
        return str(spec["fn"](**args))
    except TypeError as exc:
        return "参数不正确：%s" % exc
    except Exception as exc:
        return "执行失败：%s" % exc


# ---------------------------------------------------------------- 确认弹窗

class ConfirmGate:
    """在 worker 线程里请求确认，由主线程弹窗，避免跨线程操作 tk。"""

    def __init__(self, root):
        self.root = root
        self.q = queue.Queue()
        self.auto_all = False
        self.allowed = set()
        self._poll()

    def ask(self, tool_name, title, detail):
        if self.auto_all or tool_name in self.allowed:
            return True
        item = {"tool": tool_name, "title": title, "detail": detail,
                "ok": False, "event": threading.Event()}
        self.q.put(item)
        item["event"].wait(600)
        return item["ok"]

    def _poll(self):
        try:
            while True:
                item = self.q.get_nowait()
                ok, remember = self._dialog(item["title"], item["detail"])
                if remember:
                    self.allowed.add(item["tool"])
                item["ok"] = ok
                item["event"].set()
        except queue.Empty:
            pass
        except Exception:
            traceback.print_exc()
        try:
            self.root.after(80, self._poll)
        except Exception:
            pass

    def _dialog(self, title, detail):
        import tkinter as tk
        from tkinter import ttk

        win = tk.Toplevel(self.root)
        win.title("操作确认")
        win.configure(bg=C.PANEL)
        win.resizable(False, False)
        win.transient(self.root)
        win.attributes("-topmost", True)

        box = tk.Frame(win, bg=C.PANEL, padx=24, pady=20)
        box.pack(fill="both", expand=True)
        tk.Label(box, text="AI 请求执行操作", bg=C.PANEL, fg=C.ACCENT,
                 font=(UI_FONT, 14, "bold")).pack(anchor="w")
        tk.Label(box, text=title, bg=C.PANEL, fg=C.MUTED, justify="left",
                 font=(UI_FONT, 10)).pack(anchor="w", pady=(6, 10))

        body = tk.Text(box, height=8, width=56, bg=C.PANEL2, fg=C.TEXT,
                       relief="flat", wrap="word", font=(MONO_FONT, 9),
                       padx=12, pady=10, highlightthickness=1,
                       highlightbackground=C.BORDER, bd=0)
        body.pack(fill="both", expand=True)
        body.insert("1.0", detail)
        try:
            body.tag_configure("add", foreground=C.GREEN)
            body.tag_configure("del", foreground=C.RED)
            body.tag_configure("meta", foreground=C.MUTED)
            total = int(body.index("end-1c").split(".")[0])
            for i in range(1, total + 1):
                text = body.get("%d.0" % i, "%d.end" % i)
                if text.startswith("---") or text.startswith("+++"):
                    tag = "meta"
                elif text.startswith("+"):
                    tag = "add"
                elif text.startswith("-"):
                    tag = "del"
                elif text.startswith("@") or text.startswith("…"):
                    tag = "meta"
                else:
                    continue
                body.tag_add(tag, "%d.0" % i, "%d.end" % i)
        except Exception:
            pass
        body.configure(state="disabled")

        remember = tk.BooleanVar(value=False)
        FlatCheck(box, text="本次会话对该工具不再询问", variable=remember,
                  bg=C.PANEL, font=(UI_FONT, 9)).pack(anchor="w", pady=(12, 14))

        row = tk.Frame(box, bg=C.PANEL)
        row.pack(fill="x")
        result = {"ok": False}

        def allow():
            result["ok"] = True
            win.destroy()

        PillButton(row, text="允 许", command=allow, kind="primary",
                   height=36, padx=22, bg=C.PANEL,
                   font=(UI_FONT, 9, "bold")).pack(side="right")
        PillButton(row, text="拒 绝", command=win.destroy, kind="pearl",
                   height=36, padx=22, bg=C.PANEL,
                   font=(UI_FONT, 9)).pack(side="right", padx=(0, 8))

        win.update_idletasks()
        try:
            x = self.root.winfo_rootx() + (self.root.winfo_width() - win.winfo_width()) // 2
            y = self.root.winfo_rooty() + (self.root.winfo_height() - win.winfo_height()) // 3
            win.geometry("+%d+%d" % (max(0, x), max(0, y)))
        except Exception:
            pass

        win.grab_set()
        win.focus_force()
        enable_dark_titlebar(win)
        win.wait_window()
        return result["ok"], remember.get()


# ---------------------------------------------------------------- 主窗口

APP = None


class RoundButton:
    """圆形发送按钮（Canvas 画圆，Action Blue 实心圆 + 白色箭头）。"""

    def __init__(self, master, command, size=34, bg=None, fill=None,
                 text="↑", tip="", alt_command=None, text_alt="■",
                 fill_alt="#d70015"):
        import tkinter as tk
        self.tk = tk
        self.size = size
        self.command = command
        self.alt_command = alt_command
        self.fill = fill or C.ACCENT
        self.fill_alt = fill_alt
        self.text = text
        self.text_alt = text_alt
        self.alt = False
        self.bg = bg or C.PEARL
        self.enabled = True
        self.canvas = tk.Canvas(master, width=size, height=size, bg=self.bg,
                                highlightthickness=0, bd=0, cursor="hand2")
        self.oval = self.canvas.create_oval(1, 1, size - 1, size - 1,
                                            fill=self.fill, outline="")
        self.label = self.canvas.create_text(size / 2, size / 2 + 1, text=text,
                                             fill="#ffffff",
                                             font=(UI_FONT, 12, "bold"))
        self.tip_text = tr(tip)
        self.canvas.bind("<Button-1>", self._click)
        self.canvas.bind("<Enter>", lambda e: self._hover(True))
        self.canvas.bind("<Leave>", lambda e: self._hover(False))

    def pack(self, **kw):
        self.canvas.pack(**kw)

    def _hover(self, on):
        if not self.enabled:
            return
        self.canvas.configure(bg=C.HOVER if on else self.bg)

    def _click(self, _evt=None):
        if not self.enabled:
            return
        fn = self.alt_command if (self.alt and self.alt_command) else self.command
        if fn:
            fn()

    def set_alt(self, on):
        """生成中切成「■ 停止」，结束后切回「↑ 发送」。"""
        self.alt = bool(on) and bool(self.alt_command)
        self.canvas.itemconfigure(self.oval,
                                  fill=self.fill_alt if self.alt else self.fill)
        self.canvas.itemconfigure(
            self.label, text=self.text_alt if self.alt else self.text,
            fill="#ffffff")

    def set_enabled(self, ok):
        self.enabled = bool(ok)
        color = (self.fill_alt if self.alt else self.fill) if ok else "#d2d2d7"
        self.canvas.itemconfigure(self.oval, fill=color)
        self.canvas.itemconfigure(self.label,
                                  fill="#ffffff" if ok else "#a1a1a6")
        self.canvas.configure(cursor="hand2" if ok else "arrow")


class App:
    def __init__(self):
        import tkinter as tk
        from tkinter import ttk

        global APP, GATE, UI_LANG
        APP = self
        _install_i18n_hooks()

        self.tk = tk
        self.ttk = ttk
        self.root = tk.Tk()
        self.root.title("%s v%s" % (APP_NAME, APP_VERSION))
        self.root.configure(bg=C.BG)

        # 按系统 DPI 缩放窗口，保证高分屏下不挤成一团
        try:
            self.scale = max(1.0, self.root.winfo_fpixels("1i") / 96.0)
        except Exception:
            self.scale = 1.0
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        win_w = min(int(1180 * self.scale), sw - 40)
        win_h = min(int(800 * self.scale), sh - 80)
        self.root.geometry("%dx%d+%d+%d" % (win_w, win_h,
                                            max(0, (sw - win_w) // 2),
                                            max(0, (sh - win_h) // 3)))
        self.root.minsize(int(900 * self.scale), int(600 * self.scale))

        self.client = OllamaClient(OLLAMA_BASE)
        self.history = [{"role": "system", "content": SYSTEM_PROMPT}]
        self.busy = False
        self.stop_evt = threading.Event()
        self._turn_log_start = 0
        self.token_buf = []
        self.think_buf = []
        self._buf_lock = threading.Lock()
        self.head_printed = True
        self.stream_start = None
        self._think_active = False
        self._think_hdr = None
        self._think_hdr_mark = "think_hdr_mark"
        self._think_tick_id = 0
        self._think_t0 = None
        self._think_has_text = False
        self._turn_id = 0             # 每轮生成一个编号，旧线程的界面更新会被丢弃
        self._md_mode = False          # 下一条 body 是否按 Markdown 渲染（助手消息）
        self._md_block_start = None    # 当前助手消息正文起点，生成完后整体重排
        self.settings_page = None
        self.settings_visible = False
        self.kb_page = None
        self.kb_visible = False
        self.hw = {}
        self.totals = self._new_totals()
        self._ctx_used, self._ctx_max = 0, 0
        self.log_rows = 0
        self.usage_rows = []
        self.send_btn = None
        self.monitor = SysMonitor()
        global MONITOR
        MONITOR = self.monitor      # 给 system_info 工具用，否则工具永远读不到硬件
        self.sysinfo = {}
        self.monitor_stop = False

        # 上下文记忆：更早对话的摘要，重启也保留
        self.memory_summary = ""
        self.memory_saved = 0
        self.memory_dirty = False      # 用户在左侧栏手改、还没保存
        self.auto_summary_enabled = True
        self.summarizing = False
        self.memory_model = DEFAULT_CHAT_MODEL
        self.memory_client = OllamaClient(OLLAMA_BASE)

        # 对话项目（多会话）：每个项目独立的历史 + 记忆 + 代码目录
        self.session_id = ""
        self.session_name = ""
        self.session_created = ""
        self.session_pinned = False
        self.session_box = None
        self.session_var = None
        self._sessions = []
        self.mem_width = int(240 * self.scale)
        self.mem_collapsed = False
        self.mem_col = None
        self.mem_handle = None
        self.mem_peek = None
        self._drafts = {}          # 每个对话项目没发出去的草稿
        self._boot_session()

        cfg = load_config()
        self.cfg = cfg
        UI_LANG = "en" if str(cfg.get("language") or "zh").lower().startswith("en") else "zh"
        self.root.title("%s v%s" % (tr(APP_NAME), APP_VERSION))
        if self.history and self.history[0].get("role") == "system":
            self.history[0]["content"] = get_system_prompt()
        else:
            self.history.insert(0, {"role": "system", "content": get_system_prompt()})
        self.auto_ollama = bool(cfg.get("auto_start_ollama", True))
        self.close_ollama = bool(cfg.get("close_ollama", True))
        self.show_think = bool(cfg.get("show_think", True))
        self.auto_summary_enabled = bool(cfg.get("auto_summary", True))
        self.allow_local_apps = bool(cfg.get("allow_local_apps", False))
        self.allowed_apps = cfg.get("allowed_apps") or []
        self.local_apps = []
        self.app_checks = {}
        self.apps_scanned = False
        global PROJECT_DIR, OUTPUT_DIR, CHATLOG_DIR, NUM_CTX_PREF, KB_ENABLED, KB_DIR
        PROJECT_DIR = getattr(self, "session_project", "") or cfg.get("project_dir", "")
        OUTPUT_DIR = str(cfg.get("output_dir") or "").strip()
        CHATLOG_DIR = str(cfg.get("chatlog_dir") or "").strip()
        KB_ENABLED = bool(cfg.get("kb_enabled", True))
        KB_DIR = str(cfg.get("kb_dir") or "").strip()
        try:
            NUM_CTX_PREF = int(cfg.get("num_ctx") or 0)
        except Exception:
            NUM_CTX_PREF = 0

        self._restore_window_state(cfg)
        self._setup_style()
        self._build()
        self._load_draft()
        GATE = ConfirmGate(self.root)
        enable_dark_titlebar(self.root)

        self.root.after(50, self._flush_tokens)
        if self.auto_ollama:
            self.root.after(400, self._boot_ollama)
        else:
            self.root.after(300, self.refresh_models)
        self.root.after(600, self._start_monitor)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _boot_ollama(self):
        """启动软件时自动把 Ollama 拉起来（Ollama 没装/没启动都能兜住）。"""
        self.ollama_var.set("Ollama：启动中…")
        self.status_var.set("正在检查本地 Ollama…")

        def work():
            ok, msg = ensure_ollama()
            self.post(self.ollama_var.set, "Ollama：%s" % msg)
            if ok:
                self.post(self.refresh_models)
            else:
                self.post(self.status_var.set, "Ollama 未启动")
                self.post(self.append, "[提示] %s\n" % msg, "err")

        threading.Thread(target=work, daemon=True).start()

    def _restore_window_state(self, cfg):
        """恢复上次的窗口大小/位置；上次是最大化就继续最大化。"""
        try:
            sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
            g = str(cfg.get("window_geom") or "")
            m = re.match(r"^(\d+)x(\d+)\+(-?\d+)\+(-?\d+)$", g)
            if m:
                w, h, x, y = [int(v) for v in m.groups()]
                if (700 <= w <= sw and 500 <= h <= sh
                        and -40 <= x < sw - 200 and -20 <= y < sh - 150):
                    self.root.geometry("%dx%d+%d+%d" % (w, h, x, y))
            if cfg.get("window_zoomed"):
                self.root.state("zoomed")
        except Exception:
            pass

    def _on_close(self):
        self.monitor_stop = True
        try:
            self._capture_draft()
        except Exception:
            pass
        try:
            self.stop_generation()
        except Exception:
            pass
        try:
            self._save_session()
        except Exception:
            pass
        try:
            cfg = load_config()
            cfg["window_geom"] = self.root.geometry()
            cfg["window_zoomed"] = (self.root.state() == "zoomed")
            save_config(cfg)
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass
        if getattr(self, "close_ollama", True):
            try:
                stop_ollama(timeout=6)
            except Exception:
                pass

    # ---------------- 上下文记忆

    def _build_memory_panel(self, parent):
        tk, ttk = self.tk, self.ttk
        s = self.scale

        def px(v):
            return int(v * s)

        head = tk.Frame(parent, bg=C.PANEL, padx=px(14), pady=px(12))
        head.pack(fill="x")
        tk.Button(head, text="‹", bg=C.PANEL, fg=C.MUTED, bd=0, relief="flat",
                  activebackground=C.PANEL2, activeforeground=C.TEXT,
                  highlightthickness=0, font=(UI_FONT, 12, "bold"),
                  cursor="hand2", padx=px(4),
                  command=self._toggle_memory_bar).pack(side="right")
        tk.Label(head, text="上下文记忆", bg=C.PANEL, fg=C.TEXT,
                 font=(UI_FONT, 13, "bold")).pack(side="left")
        self.memory_state_var = tk.StringVar(value="空")
        tk.Label(head, textvariable=self.memory_state_var, bg=C.PANEL,
                 fg=C.MUTED, font=(UI_FONT, 8)).pack(side="right",
                                                    padx=(0, px(4)))

        # 底部按钮先占位，否则中间正文会把它挤出面板
        foot = tk.Frame(parent, bg=C.PANEL, padx=px(12), pady=px(10))
        foot.pack(side="bottom", fill="x")

        wrap = tk.Frame(parent, bg=C.PANEL, padx=px(12))
        wrap.pack(fill="both", expand=True)

        self.memory_text = tk.Text(wrap, bg=C.PANEL2, fg=C.TEXT,
                                   relief="flat", wrap="word",
                                   font=(UI_FONT, 9), padx=px(10),
                                   pady=px(10), bd=0, highlightthickness=1,
                                   highlightbackground=C.BORDER,
                                   highlightcolor=C.ACCENT,
                                   spacing1=px(1), spacing3=px(3),
                                   insertbackground=C.ACCENT,
                                   selectbackground="#b3d7ff",
                                   selectforeground=C.TEXT)
        sb = self.ttk.Scrollbar(wrap, orient="vertical", command=self.memory_text.yview)
        self.memory_text.configure(yscrollcommand=sb.set)
        self.memory_text.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.memory_text.tag_configure("next", foreground=C.ACCENT,
                                       font=(UI_FONT, 9, "bold"))
        self.memory_text.tag_configure("goal", foreground=C.TEXT,
                                       font=(UI_FONT, 9, "bold"))
        self.memory_text.tag_configure("req", foreground=C.ORANGE,
                                       font=(UI_FONT, 9, "bold"))
        # 手动改摘要：直接编辑，改完点「保存修改」
        self.memory_text.bind("<KeyRelease>", self._on_memory_edit)
        self.memory_text.bind("<Control-s>", lambda e: (self.save_memory_edit(), "break")[1])

        self.auto_summary_var = tk.BooleanVar(value=self.auto_summary_enabled)
        FlatCheck(foot, text="自动总结", variable=self.auto_summary_var,
                  command=self._toggle_auto_summary).pack(anchor="w")

        edit_row = tk.Frame(foot, bg=C.PANEL)
        edit_row.pack(fill="x", pady=(px(8), 0))
        self.memory_save_btn = self.ttk.Button(edit_row, text="保存修改",
                                               style="Ghost.TButton",
                                               command=self.save_memory_edit)
        self.memory_save_btn.pack(side="left")
        self.ttk.Button(edit_row, text="+ 加要求", style="Ghost.TButton",
                        command=self.add_requirement).pack(side="right")

        btns = tk.Frame(foot, bg=C.PANEL)
        btns.pack(fill="x", pady=(px(6), 0))
        self.ttk.Button(btns, text="立即总结", style="Ghost.TButton",
                        command=self.summarize_now).pack(side="left")
        self.ttk.Button(btns, text="清空记忆", style="Ghost.TButton",
                        command=self.clear_memory).pack(side="right")

        self._render_memory()

    def _toggle_memory_bar(self):
        """收起 / 展开左侧记忆栏。"""
        try:
            self.mem_collapsed = not self.mem_collapsed
            if self.mem_collapsed:
                self.mem_col.grid_remove()
                self.mem_handle.grid_remove()
                self.mem_peek.grid(row=0, column=0, sticky="ns", padx=(0, int(6 * self.scale)))
                self.body.columnconfigure(0, minsize=int(28 * self.scale))
            else:
                self.mem_peek.grid_remove()
                self.mem_col.grid()
                self.mem_handle.grid()
                self.mem_col.configure(width=self.mem_width)
                self.body.columnconfigure(0, minsize=self.mem_width)
        except Exception:
            pass

    def _drag_memory_start(self, event):
        self._drag_x = event.x_root
        self._drag_w = self.mem_width

    def _drag_memory_move(self, event):
        if self.mem_collapsed:
            return
        w = self._drag_w + (event.x_root - self._drag_x)
        lo, hi = int(160 * self.scale), int(560 * self.scale)
        w = max(lo, min(hi, w))
        self.mem_width = w
        try:
            self.mem_col.configure(width=w)
            self.body.columnconfigure(0, minsize=w)
        except Exception:
            pass

    def _render_memory(self):
        try:
            if getattr(self, "memory_dirty", False):
                return          # 用户正在改，别把他的字刷掉
            body = self.memory_summary.strip()
            if not body:
                body = ("还没有摘要。\n\n聊过几轮后会自动把早期对话压成记忆，"
                        "也可以点「立即总结」。\n\n"
                        "想加硬性要求就点「+ 加要求」，写「· 用户要求：…」，"
                        "它会一直跟着这个对话，总结时也不会被覆盖。")
            self.memory_text.delete("1.0", "end")
            self.memory_text.insert("1.0", body)
            for i, line in enumerate(body.splitlines(), start=1):
                s = line.strip()
                if s.startswith(("· 下一步", "- 下一步")):
                    self.memory_text.tag_add("next", "%d.0" % i, "%d.end" % i)
                elif s.startswith(("· 用户要求", "- 用户要求", "用户要求")):
                    self.memory_text.tag_add("req", "%d.0" % i, "%d.end" % i)
                elif s.startswith(("· 目标", "- 目标")):
                    self.memory_text.tag_add("goal", "%d.0" % i, "%d.end" % i)
            hist = max(0, len(self.history) - 1)
            lines = len([x for x in self.memory_summary.splitlines()
                         if x.strip()])
            state = "记忆 %d 行" % lines if lines else "暂无记忆"
            if hist:
                state += " · 待压缩 %d" % hist
            self.memory_state_var.set(state)
            self.memory_dirty = False
            try:
                self.memory_save_btn.configure(text="保存修改")
            except Exception:
                pass
        except Exception:
            pass

    def _on_memory_edit(self, _event=None):
        """用户动过左侧摘要：标记为待保存，自动总结先不要覆盖。"""
        try:
            cur = self.memory_text.get("1.0", "end").strip()
            is_placeholder = cur.startswith("还没有摘要。")
            self.memory_dirty = True
            if not is_placeholder:
                try:
                    self.memory_save_btn.configure(text="保存修改 ●")
                except Exception:
                    pass
        except Exception:
            pass

    def save_memory_edit(self):
        """把左侧栏里手改/新加的内容保存进当前对话项目。"""
        try:
            text = self.memory_text.get("1.0", "end").strip()
        except Exception:
            return
        if text.startswith("还没有摘要。"):
            self.status_var.set("还没写内容，直接在这里输入即可")
            return
        self.memory_summary = text
        self.memory_dirty = False
        self._save_session()
        self._render_memory()
        self.status_var.set("左侧记忆已保存，下一轮对话起生效")

    def add_requirement(self):
        """插入一条「· 用户要求：」，光标停在冒号后面方便直接写。"""
        try:
            cur = self.memory_text.get("1.0", "end").strip()
            if cur.startswith("还没有摘要。"):
                self.memory_text.delete("1.0", "end")
                cur = self.memory_summary.strip()
            if not cur:
                self.memory_text.insert("1.0", "· 用户要求：")
            else:
                self.memory_text.insert("end", "\n· 用户要求：")
            self.memory_text.focus_set()
            self.memory_text.mark_set("insert", "end-1c")
            self.memory_text.see("end")
            self._on_memory_edit()
        except Exception:
            pass

    def _load_memory(self):
        """兼容旧版本：只在没有会话文件时调用。"""
        try:
            with open(MEMORY_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            self.memory_summary = (data.get("summary") or "").strip()
            self.memory_saved = int(data.get("compressed") or 0)
        except Exception:
            self.memory_summary, self.memory_saved = "", 0

    def _save_memory(self):
        self._save_session()

    # ---------------- 对话项目（多会话）

    @staticmethod
    def _now():
        return datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    def _scan_sessions(self):
        out = []
        try:
            os.makedirs(SESSIONS_DIR, exist_ok=True)
            for fn in os.listdir(SESSIONS_DIR):
                if not fn.endswith(".json"):
                    continue
                try:
                    with open(os.path.join(SESSIONS_DIR, fn), "r",
                              encoding="utf-8") as f:
                        d = json.load(f)
                    if d.get("id"):
                        out.append(d)
                except Exception:
                    continue
        except Exception:
            pass
        out.sort(key=lambda d: (1 if d.get("pinned") else 0,
                                d.get("updated") or d.get("created") or ""),
                 reverse=True)
        return out

    def _write_session(self, data):
        try:
            os.makedirs(SESSIONS_DIR, exist_ok=True)
            path = os.path.join(SESSIONS_DIR, "%s.json" % data["id"])
            with open(path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=1)
        except Exception:
            pass

    def _boot_session(self):
        """启动：打开最近的对话项目；一个都没有就新建，并迁移旧版记忆。"""
        sessions = self._scan_sessions()
        if not sessions:
            self._load_memory()
            data = {"id": datetime.now().strftime("%Y%m%d%H%M%S%f"),
                    "name": "默认对话", "created": self._now(),
                    "updated": self._now(), "project_dir": "",
                    "pinned": False,
                    "memory": self.memory_summary,
                    "compressed": self.memory_saved, "history": []}
            self._write_session(data)
            sessions = [data]
        self._sessions = sessions
        self._apply_session(sessions[0])

    def _apply_session(self, d):
        self.session_id = d.get("id") or datetime.now().strftime("%Y%m%d%H%M%S%f")
        self.session_name = d.get("name") or "未命名对话"
        self.session_created = d.get("created") or self._now()
        self.session_project = d.get("project_dir") or ""
        self.session_pinned = bool(d.get("pinned"))
        self.memory_summary = (d.get("memory") or "").strip()
        self.memory_saved = int(d.get("compressed") or 0)
        draft = str(d.get("draft") or "")
        if draft:
            self._drafts[self.session_id] = draft
        else:
            self._drafts.pop(self.session_id, None)
        hist = [m for m in (d.get("history") or [])
                if isinstance(m, dict) and m.get("role") in ("user", "assistant", "tool")]
        self.history = [{"role": "system", "content": get_system_prompt()}] + hist

        # 每个对话项目自带一份用量统计，切回来还能看到这次的 token 总量
        tot = self._new_totals()
        saved = d.get("usage") or {}
        if isinstance(saved, dict):
            for k in tot:
                if k in saved:
                    try:
                        tot[k] = float(saved[k]) if isinstance(tot[k], float) else int(saved[k])
                    except Exception:
                        pass
        self.totals = tot
        self._ctx_used = int(tot.get("last_in") or 0)
        try:
            self.model_var  # 界面还没建好时跳过刷新
            self._refresh_conv_card()
        except Exception:
            pass

    def _save_session(self):
        if not self.session_id:
            return
        hist = [m for m in self.history if m.get("role") != "system"][-60:]
        while hist and hist[0].get("role") == "tool":
            hist.pop(0)
        data = {"id": self.session_id, "name": self.session_name,
                "created": self.session_created, "updated": self._now(),
                "project_dir": PROJECT_DIR,
                "pinned": bool(getattr(self, "session_pinned", False)),
                "memory": self.memory_summary,
                "compressed": self.memory_saved,
                "draft": self._drafts.get(self.session_id, ""),
                "usage": dict(self.totals),
                "history": hist}
        self._write_session(data)
        self._sessions = self._scan_sessions()

    def _refresh_session_box(self):
        try:
            if self.session_var is not None:
                self.session_var.set(self.session_name)
        except Exception:
            pass
        try:
            self._render_session_list()
        except Exception:
            pass

    # ---------------- DSH 风格侧边栏：会话列表（搜索 / 置顶 / 右键菜单）

    def _build_sidebar(self, parent):
        tk = self.tk
        s = self.scale

        def px(v):
            return int(v * s)

        head = tk.Frame(parent, bg=C.PANEL, padx=px(14), pady=px(12))
        head.pack(fill="x")
        tk.Button(head, text="‹", bg=C.PANEL, fg=C.MUTED, bd=0, relief="flat",
                  activebackground=C.PANEL2, activeforeground=C.TEXT,
                  highlightthickness=0, font=(UI_FONT, 12, "bold"),
                  cursor="hand2", padx=px(4),
                  command=self._toggle_memory_bar).pack(side="right")
        tk.Label(head, text="工作区", bg=C.PANEL, fg=C.TEXT,
                 font=(UI_FONT, 13, "bold")).pack(side="left")
        tk.Label(head, text="v%s" % APP_VERSION, bg=C.PANEL, fg=C.MUTED,
                 font=(UI_FONT, 8)).pack(side="left", padx=(px(6), 0),
                                          pady=(px(3), 0))

        tabs = tk.Frame(parent, bg=C.PANEL, padx=px(10), pady=px(4))
        tabs.pack(fill="x")
        self.side_tab_btns = {}
        for key, text in (("sessions", "会话"), ("memory", "记忆")):
            lab = tk.Label(tabs, text=text, bg=C.PANEL, fg=C.MUTED,
                           font=(UI_FONT, 9, "bold"), padx=px(14), pady=px(5),
                           cursor="hand2", highlightthickness=1,
                           highlightbackground=C.PANEL)
            lab.pack(side="left", padx=(0, px(6)))
            lab.bind("<Button-1>",
                     lambda e, k=key: self._show_side_tab(k))
            self.side_tab_btns[key] = lab

        self.side_body = tk.Frame(parent, bg=C.PANEL)
        self.side_body.pack(fill="both", expand=True)

        # ---- 会话页
        self.sess_panel = tk.Frame(self.side_body, bg=C.PANEL)
        new_row = tk.Frame(self.sess_panel, bg=C.PANEL, padx=px(10),
                           pady=px(8))
        new_row.pack(fill="x")
        PillButton(new_row, text="＋ 新建对话", command=self._new_session,
                   kind="primary", height=px(36), padx=px(18),
                   bg=C.PANEL, font=(UI_FONT, 9, "bold")).pack(fill="x")

        srow = tk.Frame(self.sess_panel, bg=C.PANEL, padx=px(10),
                        pady=px(2))
        srow.pack(fill="x")
        search_box = tk.Frame(srow, bg=C.PANEL2, highlightthickness=1,
                              highlightbackground="#d2d2d7",
                              highlightcolor=C.ACCENT)
        search_box.pack(fill="x")
        tk.Label(search_box, text="搜索会话", bg=C.PANEL2, fg=C.MUTED,
                 font=(UI_FONT, 8)).pack(side="left", padx=(px(9), 0))
        self.sess_search_var = tk.StringVar()
        ent = tk.Entry(search_box, textvariable=self.sess_search_var,
                       bg=C.PANEL2, fg=C.TEXT, insertbackground=C.ACCENT,
                       relief="flat", bd=0, highlightthickness=0,
                       font=(UI_FONT, 9))
        ent.pack(side="left", fill="x", expand=True, padx=px(6),
                 pady=px(6))
        self.sess_search_var.trace_add(
            "write", lambda *a: self._render_session_list())

        lwrap = tk.Frame(self.sess_panel, bg=C.PANEL, padx=px(8),
                         pady=px(6))
        lwrap.pack(fill="both", expand=True)
        self.sess_canvas = tk.Canvas(lwrap, bg=C.PANEL,
                                     highlightthickness=0, bd=0)
        ssb = self.ttk.Scrollbar(lwrap, orient="vertical",
                                 command=self.sess_canvas.yview)
        self.sess_canvas.configure(yscrollcommand=ssb.set)
        self.sess_canvas.pack(side="left", fill="both", expand=True)
        ssb.pack(side="right", fill="y")
        self.sess_list_frame = tk.Frame(self.sess_canvas, bg=C.PANEL)
        self._sess_win = self.sess_canvas.create_window(
            (0, 0), window=self.sess_list_frame, anchor="nw")

        def _sess_sync(_e=None):
            try:
                self.sess_canvas.itemconfigure(
                    self._sess_win, width=self.sess_canvas.winfo_width())
                self.sess_canvas.configure(
                    scrollregion=self.sess_canvas.bbox("all"))
            except Exception:
                pass

        self.sess_list_frame.bind("<Configure>", _sess_sync)
        self.sess_canvas.bind("<Configure>", _sess_sync)

        def _sess_wheel(event):
            try:
                self.sess_canvas.yview_scroll(int(-event.delta / 120), "units")
            except Exception:
                pass

        def _bind_wheel(w):
            try:
                w.bind("<MouseWheel>", _sess_wheel, add="+")
                for c in w.winfo_children():
                    _bind_wheel(c)
            except Exception:
                pass

        self._bind_sess_wheel = _bind_wheel

        tk.Label(self.sess_panel, text="右键会话：置顶 / 重命名 / 删除",
                 bg=C.PANEL, fg=C.MUTED, font=(UI_FONT, 8)).pack(
            anchor="w", padx=px(12), pady=(0, px(8)))

        # ---- 记忆页（沿用原来的上下文记忆面板）
        self.mem_panel = tk.Frame(self.side_body, bg=C.PANEL)
        self._build_memory_panel(self.mem_panel)
        self._show_side_tab("sessions")

    def _show_side_tab(self, key):
        self.side_tab = key
        for k, panel in (("sessions", getattr(self, "sess_panel", None)),
                         ("memory", getattr(self, "mem_panel", None))):
            if panel is not None:
                panel.pack_forget()
        for k, btn in getattr(self, "side_tab_btns", {}).items():
            on = (k == key)
            btn.configure(bg=C.ACCENT_SOFT if on else C.PANEL,
                          fg=C.ACCENT if on else C.MUTED,
                          highlightbackground=C.ACCENT_SOFT if on else C.PANEL)
        panel = self.sess_panel if key == "sessions" else self.mem_panel
        try:
            panel.pack(fill="both", expand=True)
        except Exception:
            return
        if key == "sessions":
            self._render_session_list()

    def _render_session_list(self):
        frame = getattr(self, "sess_list_frame", None)
        if frame is None:
            return
        try:
            for w in frame.winfo_children():
                w.destroy()
        except Exception:
            return
        q = ""
        try:
            q = self.sess_search_var.get().strip().lower()
        except Exception:
            pass
        sessions = self._scan_sessions()
        if q:
            sessions = [d for d in sessions
                        if q in (d.get("name") or "").lower()
                        or q in (d.get("memory") or "").lower()]
        if not sessions:
            tk.Label(frame,
                     text=("没有匹配的会话" if q else "还没有会话，点上面新建"),
                     bg=C.PANEL, fg=C.MUTED, font=(UI_FONT, 8),
                     anchor="w", justify="left").pack(fill="x", padx=6,
                                                      pady=8)
        for d in sessions:
            sid = d.get("id") or ""
            active = sid == self.session_id
            pinned = bool(d.get("pinned"))
            bg = C.ACCENT_SOFT if active else C.PANEL
            card = tk.Frame(frame, bg=bg, highlightthickness=1,
                            highlightbackground=(
                                C.ACCENT_SOFT if active else C.PANEL),
                            padx=int(9 * self.scale), pady=int(7 * self.scale),
                            cursor="hand2")
            card.pack(fill="x", padx=2, pady=2)
            if active:
                tk.Frame(card, bg=C.ACCENT, width=3).pack(
                    side="left", fill="y", padx=(0, 7))
            body = tk.Frame(card, bg=bg)
            body.pack(side="left", fill="x", expand=True)
            name = (d.get("name") or "未命名").strip()
            title = ("★ " if pinned else "") + name
            if len(title) > 15:
                title = title[:14] + "…"
            trow = tk.Frame(body, bg=bg)
            trow.pack(fill="x")
            lab_title = tk.Label(trow, text=title, bg=bg,
                                 fg=C.TEXT if active else C.INK_SOFT,
                                 font=(UI_FONT, 9,
                                       "bold" if active else "normal"),
                                 anchor="w")
            lab_title.pack(side="left", fill="x", expand=True)
            hist_n = len(d.get("history") or [])
            tk.Label(trow, text="●", bg=bg,
                     fg=C.GREEN if hist_n else "#d2d2d7",
                     font=(UI_FONT, 7)).pack(side="right")
            updated = str(d.get("updated") or d.get("created") or "")
            short_t = updated[5:16] if len(updated) >= 16 else updated
            usage = d.get("usage") or {}
            meta_bits = [short_t] if short_t else []
            if isinstance(usage, dict):
                turns = int(usage.get("turns") or 0)
                tok = int(usage.get("in") or 0) + int(usage.get("out") or 0)
                if turns:
                    meta_bits.append("%d 步" % turns)
                if tok:
                    meta_bits.append("%s tok" % self._fmt_speed(tok))
            lab_meta = tk.Label(body, text=" · ".join(meta_bits), bg=bg,
                                fg=C.MUTED, font=(MONO_FONT, 8), anchor="w")
            lab_meta.pack(fill="x", pady=(2, 0))
            for w in (card, body, trow, lab_title, lab_meta):
                w.bind("<Button-1>",
                       lambda e, dd=d: self._switch_session(dd))
                w.bind("<Button-3>",
                       lambda e, dd=d: self._session_menu(e, dd))
                w.bind("<MouseWheel>",
                       lambda e: self.sess_canvas.yview_scroll(
                           int(-e.delta / 120), "units"))
        try:
            self._bind_sess_wheel(frame)
            self.sess_canvas.configure(
                scrollregion=self.sess_canvas.bbox("all"))
        except Exception:
            pass

    def _switch_session(self, d):
        if not d or d.get("id") == self.session_id or self.busy:
            return
        self._capture_draft()
        self._save_session()
        self._apply_session(d)
        self._after_session_switch()

    def _read_session(self, sid):
        try:
            path = os.path.join(SESSIONS_DIR, "%s.json" % sid)
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return None

    def _session_menu(self, event, d):
        try:
            menu = self.tk.Menu(self.root, tearoff=0, bg=C.PANEL,
                                fg=C.TEXT, activebackground=C.ACCENT,
                                activeforeground="#ffffff", bd=0,
                                font=(UI_FONT, 9))
            menu.add_command(
                label="取消置顶" if d.get("pinned") else "置顶会话",
                command=lambda: self._toggle_session_pin(d))
            if d.get("id") != self.session_id:
                menu.add_command(label="打开会话",
                                 command=lambda: self._switch_session(d))
            menu.add_command(label="重命名…",
                             command=lambda: self._rename_session_dialog(d))
            menu.add_command(label="删除…",
                             command=lambda: self._delete_session_by(d))
            menu.tk_popup(event.x_root, event.y_root)
        except Exception:
            pass

    def _rename_session_dialog(self, d):
        from tkinter import simpledialog
        old = d.get("name") or "未命名"
        name = simpledialog.askstring("重命名对话", "新的名字：",
                                      initialvalue=old, parent=self.root)
        if not name or not name.strip():
            return
        name = name.strip()
        if d.get("id") == self.session_id:
            self.session_name = name
            self._save_session()
        else:
            rec = self._read_session(d.get("id"))
            if rec:
                rec["name"] = name
                self._write_session(rec)
                self._sessions = self._scan_sessions()
        self._refresh_session_box()
        self.status_var.set("已重命名为「%s」" % name)

    def _delete_session_by(self, d):
        from tkinter import messagebox
        sid = d.get("id")
        if not sid:
            return
        if sid == self.session_id:
            self._delete_session()
            return
        if not messagebox.askyesno(
                "删除对话",
                "确定删除「%s」？它的聊天记录和记忆都会一起删掉。"
                % (d.get("name") or "未命名"), parent=self.root):
            return
        try:
            os.remove(os.path.join(SESSIONS_DIR, "%s.json" % sid))
        except Exception:
            pass
        self._drafts.pop(sid, None)
        self._sessions = self._scan_sessions()
        self._refresh_session_box()
        self.status_var.set("已删除对话「%s」" % (d.get("name") or ""))

    def _toggle_session_pin(self, d):
        sid = d.get("id")
        if not sid:
            return
        rec = self._read_session(sid)
        if not rec:
            return
        rec["pinned"] = not bool(rec.get("pinned"))
        self._write_session(rec)
        if sid == self.session_id:
            self.session_pinned = bool(rec["pinned"])
        self._sessions = self._scan_sessions()
        self._refresh_session_box()
        self.status_var.set("已%s会话「%s」" % (
            "置顶" if rec["pinned"] else "取消置顶",
            rec.get("name") or "未命名"))

    def _on_session_pick(self, _event=None):
        name = self.session_var.get() if self.session_var else ""
        if not name or name == self.session_name:
            return
        target = None
        for d in self._scan_sessions():
            if (d.get("name") or "未命名") == name:
                target = d
                break
        if not target:
            self._refresh_session_box()
            return
        self._switch_session(target)

    def _after_session_switch(self):
        global PROJECT_DIR
        PROJECT_DIR = self.session_project or ""
        try:
            self._refresh_project_label()
        except Exception:
            pass
        self._render_memory()
        self._render_history()
        self._refresh_session_box()
        self._load_draft()
        self.status_var.set("已切换到「%s」" % self.session_name)

    def _capture_draft(self):
        """切走前把没发出去的输入存到当前对话项目，切回还能接着写。"""
        try:
            if getattr(self, "_ph_on", False):
                text = ""
            else:
                text = self.input.get("1.0", "end").strip()
        except Exception:
            return
        if not self.session_id:
            return
        if text:
            self._drafts[self.session_id] = text
        else:
            self._drafts.pop(self.session_id, None)

    def _load_draft(self):
        try:
            text = self._drafts.get(self.session_id, "")
            self.input.delete("1.0", "end")
            if text:
                self.input.insert("1.0", text)
                self.input.configure(fg=C.TEXT)
                self._ph_on = False
            else:
                self._show_placeholder()
        except Exception:
            pass

    def _new_session(self):
        # 直接新建并切过去，不再弹窗问名字；首句话发出后由 _maybe_autoname 自动命名
        default = "对话 %d" % (len(self._scan_sessions()) + 1)
        name = default
        exist = {d.get("name") for d in self._scan_sessions()}
        base, n = name, 2
        while name in exist:
            name = "%s %d" % (base, n)
            n += 1
        self._capture_draft()
        self._save_session()
        data = {"id": datetime.now().strftime("%Y%m%d%H%M%S%f"),
                "name": name, "created": self._now(), "updated": self._now(),
                "project_dir": PROJECT_DIR, "pinned": False,
                "memory": "", "compressed": 0,
                "history": []}
        self._write_session(data)
        self._apply_session(data)
        self._after_session_switch()
        self.status_var.set("已新建对话项目「%s」" % name)

    def _rename_session(self):
        from tkinter import simpledialog
        name = simpledialog.askstring("重命名对话项目", "新的名字：",
                                      initialvalue=self.session_name,
                                      parent=self.root)
        if not name or not name.strip():
            return
        self.session_name = name.strip()
        self._save_session()
        self._refresh_session_box()
        self.status_var.set("已重命名为「%s」" % self.session_name)

    def _maybe_autoname(self, text):
        """新建的「对话 N」在第一句话后自动改成问题摘要，省得手动重命名。"""
        name = (self.session_name or "").strip()
        if not (name in ("默认对话", "未命名对话") or re.match(r"^对话 \d+$", name)):
            return
        users = sum(1 for m in self.history if m.get("role") == "user")
        if users != 1:
            return
        new = re.sub(r"\s+", " ", text).strip()
        new = re.sub(r"^(请帮我|帮我|请|麻烦)+", "", new).strip()
        if len(new) < 2:
            return
        new = new[:16] + ("…" if len(new) > 16 else "")
        self.session_name = new
        try:
            self._save_session()
            self._refresh_session_box()
        except Exception:
            pass

    def _delete_session(self):
        from tkinter import messagebox
        if not messagebox.askyesno(
                "删除对话项目",
                "确定删除「%s」？它的聊天记录和记忆都会一起删掉。"
                % self.session_name, parent=self.root):
            return
        try:
            os.remove(os.path.join(SESSIONS_DIR, "%s.json" % self.session_id))
        except Exception:
            pass
        self._drafts.pop(self.session_id, None)
        sessions = self._scan_sessions()
        if not sessions:
            data = {"id": datetime.now().strftime("%Y%m%d%H%M%S%f"),
                    "name": "默认对话", "created": self._now(),
                    "updated": self._now(), "project_dir": PROJECT_DIR,
                    "pinned": False,
                    "memory": "", "compressed": 0, "history": []}
            self._write_session(data)
            sessions = [data]
        self._apply_session(sessions[0])
        self._after_session_switch()
        self.status_var.set("已删除该对话项目")

    def _render_history(self):
        """切换对话项目时把历史回放到聊天区（跳过工具原始输出）。"""
        try:
            self.chat.configure(state="normal")
            self.chat.delete("1.0", "end")
            self.chat.configure(state="disabled")
        except Exception:
            return
        rendered = False
        for m in self.history[1:]:
            role = m.get("role")
            content = (m.get("content") or "").strip()
            if not content:
                continue
            if content.startswith("【工具 ") and "返回】" in content[:40]:
                continue      # 非原生工具调用的结果，不当作"你"说的话回放
            if role == "user":
                self.append("你\n", "role_user")
                self.append(content + "\n\n", "body")
                rendered = True
            elif role == "assistant":
                calls, shown = extract_text_tool_calls(content)
                if calls and not shown.strip():
                    continue
                self.append("助手\n", "role_agent")
                self._append_md_message((shown or content) + "\n\n")
                rendered = True
        if not rendered:
            self.append("新对话已就绪\n", "role_sys")
            self.append("直接输入任务开始，或输入 / 查看斜杠命令；\n"
                        "左侧可切换会话 / 编辑记忆，右侧可看用量与项目文件。\n",
                        "hint")
        try:
            self.chat.see("end")
        except Exception:
            pass

    def _toggle_auto_summary(self):
        self.auto_summary_enabled = bool(self.auto_summary_var.get())
        self.status_var.set("自动总结：" + ("开" if self.auto_summary_enabled else "关"))

    def summarize_now(self):
        if self.summarizing:
            self.status_var.set("正在总结，稍等…")
            return
        threading.Thread(target=self._compress_context, args=(True,), daemon=True).start()

    def clear_memory(self):
        self.memory_summary = ""
        self.memory_saved = 0
        self.memory_dirty = False
        self._save_memory()
        self._render_memory()
        self.status_var.set("已清空上下文记忆")

    def _system_prompt(self):
        if self.memory_summary:
            return (SYSTEM_PROMPT +
                    "\n\n【当前对话项目：%s】" % self.session_name +
                    "\n【上下文记忆：更早对话的摘要，回答时直接参考】\n" +
                    self.memory_summary +
                    "\n（记忆里的「下一步」就是没做完的事，用户说「继续」时从那里接着做。）"
                    "\n（记忆里「· 用户要求」是用户亲手写下的硬性要求，必须遵守；"
                    "如果和某条旧决定冲突，以用户要求为准。）")
        return SYSTEM_PROMPT + "\n\n【当前对话项目：%s】" % self.session_name

    def _kb_context(self, query):
        """检索知识库，拼成提示词里的一段；返回 (文本, 来源文件名列表)。"""
        if not KB_ENABLED:
            return "", []
        try:
            hits = kb_search(query)
        except Exception:
            return "", []
        parts, src, total = [], [], 0
        for i, (_score, c) in enumerate(hits, 1):
            piece = (c.get("t") or "").strip()
            if not piece:
                continue
            name = os.path.basename(c.get("p") or "")
            block = "[%d] %s · 片段%d\n%s" % (i, name,
                                             int(c.get("n") or 0) + 1, piece)
            if total + len(block) > KB_MAX_CHARS:
                break
            parts.append(block)
            total += len(block)
            if name and name not in src:
                src.append(name)
        if not parts:
            return "", []
        text = ("\n\n【知识库资料：用户自己添加的文档，回答时优先依据这些内容；"
                "引用到的句子末尾用（文件名）注明来源；资料里没有的不要编】\n"
                + "\n\n".join(parts))
        return text, src

    @staticmethod
    def _transcript(msgs, limit=6000):
        lines = []
        for m in msgs:
            role = m.get("role")
            content = (m.get("content") or "").strip()
            if not content:
                continue
            tag = {"user": "用户", "tool": "工具结果"}.get(role, "助手")
            if content.startswith("【工具 ") and "返回】" in content[:40]:
                tag = "工具结果"
            if role == "tool" and m.get("tool_name"):
                tag = "工具结果(%s)" % m["tool_name"]
            lines.append("%s：%s" % (tag, content))
        return "\n".join(lines)[-limit:]

    @staticmethod
    def _tool_facts(msgs):
        """从历史里捞出真正执行过的写文件/编译动作，作为「已完成」的事实依据。"""
        facts = []
        for m in msgs:
            content = (m.get("content") or "").strip()
            name = m.get("tool_name") or ""
            if m.get("role") == "user" and content.startswith("【工具 "):
                head = content.split("\n", 1)
                name = head[0][4:].split(" 返回】")[0].strip()
                content = head[1] if len(head) > 1 else ""
            if name in ("create_file", "edit_file", "compile_check",
                        "run_shell", "undo_last_edit"):
                first = content.strip().split("\n")[0][:80]
                if first:
                    facts.append("%s → %s" % (name, first))
        return facts

    @staticmethod
    def _done_line(facts):
        """把工具记录压成一句「已完成」，比小模型自己回忆更准。"""
        acts, seen = [], set()
        for f in facts:
            tool, _, rest = f.partition(" → ")
            rest = rest.strip()
            m = re.search(r"([\w\-.]+\.(?:c|h|cpp|cc|cxx|py|js|ts|html|css|md|json))",
                          rest)
            fn = m.group(1) if m else ""
            if tool == "create_file":
                item = "新建 %s" % (fn or "文件")
            elif tool == "edit_file":
                item = "修改 %s" % (fn or "文件")
            elif tool == "undo_last_edit":
                item = "撤销 %s 的修改" % (fn or "文件")
            elif tool == "compile_check":
                item = ("编译通过 %s" if "通过" in rest else "编译报错 %s") % (fn or "")
            else:
                continue
            item = item.strip()
            if item and item not in seen:
                seen.add(item)
                acts.append(item)
        return "、".join(acts[-4:])

    @staticmethod
    def _merge_done(text, done):
        """用真实的工具记录替换摘要里的「已完成」一行。"""
        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        out, placed = [], False
        for ln in lines:
            if ln.startswith(("· 已完成", "- 已完成", "已完成")):
                out.append("· 已完成：" + done)
                placed = True
            else:
                out.append(ln)
        if not placed:
            out2 = []
            for ln in out:
                out2.append(ln)
                if ln.startswith(("· 目标", "- 目标")):
                    out2.append("· 已完成：" + done)
            out = out2 if len(out2) > len(out) else (["· 已完成：" + done] + out)
        return "\n".join(out)

    @staticmethod
    def _keep_user_lines(old, new):
        """总结时保住用户亲手写的「· 用户要求」行。"""
        keep = [ln.strip() for ln in (old or "").splitlines()
                if ln.strip().startswith(("· 用户要求", "- 用户要求", "用户要求"))]
        if not keep:
            return new
        lines = [ln.rstrip() for ln in (new or "").splitlines()]
        joined = "\n".join(lines)
        extra = [k for k in keep if k not in joined]
        if extra:
            lines += [""] + extra
        return "\n".join(lines).strip()

    def _compress_context(self, force=False):
        """把较早的对话压成摘要，腾出上下文并保留关键信息。"""
        if self.summarizing:
            return
        msgs = [m for m in self.history if m.get("role") != "system"]
        need = 4 if force else COMPRESS_TRIGGER
        if len(msgs) < need:
            if force:
                self.post(self.append, "（对话还太短，暂时不用总结）\n", "hint")
            return

        self.summarizing = True
        self.post(self.status_var.set, "正在整理上下文记忆…")
        snapshot = list(self.history)
        keep = 0 if force else COMPRESS_KEEP
        old, rest = (msgs[:], []) if keep == 0 else (msgs[:-keep], msgs[-keep:])
        while rest and rest[0].get("role") == "tool":
            rest.pop(0)
        prompt = "【已有记忆】\n%s\n\n【新增对话】\n%s" % (
            self.memory_summary or "（空）", self._transcript(old))
        facts = self._tool_facts(old)
        if facts:
            prompt += "\n\n【工具执行记录（不是模型说的，是真实发生过的，写进「已完成」）】\n" + \
                      "\n".join(facts[-12:])
        try:
            msg, _metrics = self.memory_client.chat(
                self.memory_model,
                [{"role": "system", "content": SUMMARY_PROMPT},
                 {"role": "user", "content": prompt[:8000]}],
                None, None, timeout=300)
            text = (msg.get("content") or "").strip()
        except Exception as exc:
            self.post(self.append, "（上下文总结失败：%s）\n" % exc, "hint")
            self.post(self.status_var.set, "总结失败")
            self.summarizing = False
            return

        if text:
            done = self._done_line(facts)
            if done:
                text = self._merge_done(text, done)
            text = self._keep_user_lines(self.memory_summary, text)
            self.memory_summary = text
            self.memory_saved += len(old)
            self._save_memory()
            # 总结期间如果用户又发了消息，就只更新摘要，不动现有历史
            if len(self.history) == len(snapshot):
                self.history = [snapshot[0]] + rest
                self._save_memory()
            self.post(self._render_memory)
            self.post(self.append, "（已把 %d 条较早的对话压缩进左侧记忆）\n" % len(old), "hint")
            self.post(self.status_var.set, "上下文记忆已更新")
        self.summarizing = False

    # ---------------- 样式

    def _setup_style(self):
        ttk = self.ttk
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure(".", background=C.BG, foreground=C.TEXT,
                        font=(UI_FONT, 10))
        style.configure("TFrame", background=C.BG)
        style.configure("Card.TFrame", background=C.PANEL, relief="flat")
        style.configure("TLabel", background=C.BG, foreground=C.TEXT)
        style.configure("Card.TLabel", background=C.PANEL, foreground=C.TEXT)
        style.configure("Muted.TLabel", background=C.PANEL, foreground=C.MUTED,
                        font=(UI_FONT, 9))
        style.configure("Title.TLabel", background=C.PANEL, foreground=C.TEXT,
                        font=(UI_FONT, 15, "bold"))
        style.configure("Sub.TLabel", background=C.PANEL, foreground=C.MUTED,
                        font=(UI_FONT, 9))

        style.configure("Accent.TButton", background=C.ACCENT,
                        foreground="#ffffff", borderwidth=0,
                        focuscolor=C.ACCENT, padding=(18, 8),
                        font=(UI_FONT, 10, "bold"))
        style.map("Accent.TButton",
                  background=[("active", C.ACCENT_HOVER),
                              ("disabled", "#e8e8ed")],
                  foreground=[("disabled", "#a1a1a6")])

        # 紧凑工具按钮：Pearl 底 + 发丝边，对应 Apple 的 utility rect grammar
        style.configure("Ghost.TButton", background=C.PEARL,
                        foreground=C.TEXT, borderwidth=1,
                        bordercolor=C.BORDER, lightcolor=C.PEARL,
                        darkcolor=C.PEARL, focuscolor=C.PEARL,
                        relief="solid", padding=(12, 6),
                        font=(UI_FONT, 9))
        style.map("Ghost.TButton",
                  background=[("active", C.PANEL2),
                              ("disabled", C.PANEL2)],
                  foreground=[("disabled", "#a1a1a6")],
                  bordercolor=[("active", "#d2d2d7")],
                  lightcolor=[("active", C.PANEL2)],
                  darkcolor=[("active", C.PANEL2)])

        style.configure("TCheckbutton", background=C.BG, foreground=C.TEXT,
                        focuscolor=C.BG, font=(UI_FONT, 9))
        style.map("TCheckbutton", background=[("active", C.BG)],
                  foreground=[("active", C.TEXT)])

        style.configure("TCombobox", fieldbackground=C.PANEL2,
                        background=C.PANEL2, foreground=C.TEXT,
                        arrowcolor=C.MUTED, borderwidth=0, padding=6,
                        font=(UI_FONT, 9))
        style.configure("Model.TCombobox", fieldbackground=C.PANEL2,
                        background=C.PANEL2, foreground=C.TEXT,
                        arrowcolor=C.MUTED, borderwidth=0, padding=3,
                        bordercolor=C.PANEL2, lightcolor=C.PANEL2,
                        darkcolor=C.PANEL2, relief="flat",
                        font=(UI_FONT, 9))
        style.map("Model.TCombobox",
                  fieldbackground=[("readonly", C.PANEL2),
                                   ("active", C.HOVER)],
                  bordercolor=[("focus", C.PANEL2), ("!focus", C.PANEL2)],
                  lightcolor=[("focus", C.PANEL2), ("!focus", C.PANEL2)],
                  darkcolor=[("focus", C.PANEL2), ("!focus", C.PANEL2)],
                  foreground=[("readonly", C.TEXT)])
        style.map("TCombobox",
                  fieldbackground=[("readonly", C.PANEL2)],
                  foreground=[("readonly", C.TEXT)])
        self.root.option_add("*TCombobox*Listbox.background", C.PANEL)
        self.root.option_add("*TCombobox*Listbox.foreground", C.TEXT)
        self.root.option_add("*TCombobox*Listbox.selectBackground", C.ACCENT)
        self.root.option_add("*TCombobox*Listbox.selectForeground", "#ffffff")

        style.configure("Vertical.TScrollbar",
                        background="#c7c7cc", troughcolor=C.PANEL2,
                        bordercolor=C.PANEL2, darkcolor="#c7c7cc",
                        lightcolor="#c7c7cc", arrowcolor=C.MUTED,
                        borderwidth=0, arrowsize=10, width=9)
        style.map("Vertical.TScrollbar",
                  background=[("active", "#a1a1a6")])

        # 右栏 / 文件树 / 用量明细共用浅色表格
        style.configure("Mini.Treeview", background=C.PANEL,
                        fieldbackground=C.PANEL, foreground=C.TEXT,
                        rowheight=int(21 * self.scale), borderwidth=0,
                        font=(MONO_FONT, 8))
        style.configure("Mini.Treeview.Heading", background=C.PANEL2,
                        foreground=C.MUTED, relief="flat",
                        font=(UI_FONT, 8))
        style.map("Mini.Treeview",
                  background=[("selected", C.ACCENT_SOFT)],
                  foreground=[("selected", C.TEXT)])

    # ---------------- 布局

    def _build(self):
        tk, ttk = self.tk, self.ttk
        root = self.root
        s = self.scale

        def px(v):
            return int(v * s)

        # ---------- Apple 全局导航：纯黑细条（global-nav） ----------
        nav = tk.Frame(root, bg=C.NAV_BG, height=px(46))
        nav.pack(fill="x")
        nav.pack_propagate(False)

        brand = tk.Frame(nav, bg=C.NAV_BG)
        brand.pack(side="left", padx=px(20))
        mark = tk.Canvas(brand, width=px(16), height=px(16), bg=C.NAV_BG,
                         highlightthickness=0, bd=0)
        mark.pack(side="left", pady=px(15))
        mark.create_oval(px(3), px(3), px(13), px(13),
                         fill=C.ACCENT_ON_DARK, outline="")
        tk.Label(brand, text=APP_NAME, bg=C.NAV_BG, fg=C.NAV_TEXT,
                 font=(UI_FONT, 11, "bold")).pack(
            side="left", padx=(px(8), 0), pady=px(12))
        tk.Label(brand, text="v%s" % APP_VERSION, bg=C.NAV_BG,
                 fg=C.NAV_MUTED, font=(UI_FONT, 8)).pack(
            side="left", padx=(px(8), 0), pady=px(14))

        def nav_link(text, cmd):
            b = tk.Button(nav, text=text, bg=C.NAV_BG, fg=C.NAV_TEXT, bd=0,
                          relief="flat", highlightthickness=0,
                          activebackground=C.NAV_HOVER,
                          activeforeground=C.NAV_TEXT, font=(UI_FONT, 9),
                          cursor="hand2", padx=px(11), pady=px(4),
                          command=cmd)
            b.pack(side="right", padx=(px(2), px(6)), pady=px(10))
            b.bind("<Enter>", lambda e, w=b: w.configure(bg=C.NAV_HOVER))
            b.bind("<Leave>", lambda e, w=b: w.configure(bg=C.NAV_BG))
            return b

        nav_link("设置", self.toggle_settings)
        nav_link("知识库", self.toggle_kb)
        nav_link("清空对话", self.clear_chat)
        tk.Label(nav, text="Ollama · %s" % OLLAMA_BASE, bg=C.NAV_BG,
                 fg=C.NAV_MUTED, font=(UI_FONT, 8)).pack(
            side="right", padx=(0, px(14)), pady=px(14))

        # ---------- 项目 + 安全模式工具条（白色 sub-nav + 发丝线） ----------
        tools = tk.Frame(root, bg=C.PANEL, padx=px(18), pady=px(8))
        tools.pack(fill="x")
        self.proj_bar = tools

        def link_btn(parent, text, cmd):
            b = tk.Button(parent, text=text, bg=C.PANEL, fg=C.ACCENT,
                          activebackground=C.PANEL,
                          activeforeground=C.ACCENT_HOVER, bd=0,
                          relief="flat", highlightthickness=0,
                          font=(UI_FONT, 9), cursor="hand2", padx=px(2),
                          pady=px(2), command=cmd)
            b.bind("<Enter>", lambda e, w=b: w.configure(fg=C.ACCENT_HOVER))
            b.bind("<Leave>", lambda e, w=b: w.configure(fg=C.ACCENT))
            return b

        link_btn(tools, "打开输出目录", self.open_log).pack(side="right")
        link_btn(tools, "导出对话", self.export_chat).pack(
            side="right", padx=(0, px(14)))

        self.project_var = tk.StringVar()
        self._refresh_project_label()
        link_btn(tools, "选择代码项目", self.choose_project).pack(side="left")
        tk.Label(tools, textvariable=self.project_var, bg=C.PANEL,
                 fg=C.MUTED, font=(UI_FONT, 9), anchor="w").pack(
            side="left", padx=(px(10), px(12)))
        tk.Frame(tools, bg=C.BORDER, width=1,
                 height=px(18)).pack(side="left", padx=(0, px(12)))

        self.auto_var = tk.BooleanVar(value=False)
        FlatCheck(tools, text="自动批准工具", variable=self.auto_var,
                  bg=C.PANEL, command=self._on_auto_toggle).pack(side="left")
        self.shell_var = tk.BooleanVar(value=False)
        FlatCheck(tools, text="允许执行命令", variable=self.shell_var,
                  bg=C.PANEL, command=self._on_shell_toggle).pack(
            side="left", padx=(px(14), 0))
        self.plan_var = tk.BooleanVar(value=False)
        FlatCheck(tools, text="计划模式", variable=self.plan_var,
                  bg=C.PANEL, command=self._on_plan_toggle).pack(
            side="left", padx=(px(14), 0))

        self.proj_line = tk.Frame(root, bg=C.BORDER, height=1)
        self.proj_line.pack(fill="x")
        body = tk.Frame(root, bg=C.BG, padx=px(16), pady=px(12))
        body.pack(fill="both", expand=True)
        self.body = body
        body.columnconfigure(0, weight=0, minsize=self.mem_width)
        body.columnconfigure(1, weight=0, minsize=px(8))
        body.columnconfigure(2, weight=1)
        body.columnconfigure(3, weight=0, minsize=px(340))
        body.rowconfigure(0, weight=1)

        mem_col = tk.Frame(body, bg=C.PANEL, width=self.mem_width,
                           highlightthickness=1,
                           highlightbackground=C.BORDER,
                           highlightcolor=C.BORDER)
        mem_col.grid(row=0, column=0, sticky="nsew", padx=(0, px(2)))
        mem_col.pack_propagate(False)
        self.mem_col = mem_col
        self._build_sidebar(mem_col)

        # 折叠后露出的窄条
        self.mem_peek = tk.Frame(body, bg=C.PANEL, width=px(26),
                                 highlightthickness=1,
                                 highlightbackground=C.BORDER)
        self.mem_peek.pack_propagate(False)
        tk.Button(self.mem_peek, text="侧\n栏\n›", bg=C.PANEL, fg=C.MUTED,
                  bd=0, relief="flat", activebackground=C.PANEL2,
                  activeforeground=C.ACCENT, font=(UI_FONT, 9),
                  cursor="hand2", highlightthickness=0,
                  command=self._toggle_memory_bar).pack(
            fill="both", expand=True)

        # 宽度拖拽条（隐藏的 8px 间隙）
        self.mem_handle = tk.Frame(body, bg=C.BG, width=px(8),
                                   cursor="sb_h_double_arrow")
        self.mem_handle.grid(row=0, column=1, sticky="ns")
        self.mem_handle.bind("<Button-1>", self._drag_memory_start)
        self.mem_handle.bind("<B1-Motion>", self._drag_memory_move)
        self.mem_handle.bind("<Enter>",
                             lambda e: self.mem_handle.configure(bg=C.ACCENT))
        self.mem_handle.bind("<Leave>",
                             lambda e: self.mem_handle.configure(bg=C.BG))

        left_col = tk.Frame(body, bg=C.PANEL, highlightthickness=1,
                            highlightbackground=C.BORDER,
                            highlightcolor=C.BORDER)
        left_col.grid(row=0, column=2, sticky="nsew", padx=(0, px(12)))

        right_wrap = tk.Frame(body, bg=C.PANEL2, width=px(360))
        right_wrap.grid(row=0, column=3, sticky="nsew")
        right_wrap.grid_propagate(False)
        right_canvas = tk.Canvas(right_wrap, bg=C.PANEL2,
                                 highlightthickness=0, bd=0)
        right_sb = ttk.Scrollbar(right_wrap, orient="vertical",
                                 command=right_canvas.yview)
        self.right_canvas, self.right_sb = right_canvas, right_sb
        right_canvas.configure(yscrollcommand=right_sb.set)
        right_canvas.pack(side="left", fill="both", expand=True)
        right_sb.pack(side="right", fill="y")
        right_col = tk.Frame(right_canvas, bg=C.PANEL2)
        self._right_win = right_canvas.create_window((0, 0), window=right_col,
                                                     anchor="nw")

        def _right_sync(event=None):
            try:
                right_canvas.itemconfigure(self._right_win,
                                           width=right_canvas.winfo_width())
                need = (right_col.winfo_reqheight()
                        > right_canvas.winfo_height() + 4)
                if need and not right_sb.winfo_ismapped():
                    right_sb.pack(side="right", fill="y")
                elif not need and right_sb.winfo_ismapped():
                    right_sb.pack_forget()
                right_canvas.configure(scrollregion=right_canvas.bbox("all"))
            except Exception:
                pass

        right_col.bind("<Configure>", _right_sync)
        right_canvas.bind("<Configure>", _right_sync)

        def _right_wheel(event):
            try:
                right_canvas.yview_scroll(int(-event.delta / 120), "units")
            except Exception:
                pass

        def _bind_wheel(w):
            try:
                w.bind("<MouseWheel>", _right_wheel)
                for c in w.winfo_children():
                    _bind_wheel(c)
            except Exception:
                pass

        self.root.after(200, lambda: _bind_wheel(right_col))

        # Apple 风格右栏：分段页签（运行 / 用量 / 文件）+ 白色卡片
        self.right_tab_bar = tk.Frame(right_col, bg=C.PANEL2, padx=px(8),
                                      pady=px(8))
        self.right_tab_bar.pack(fill="x", padx=(0, px(1)))
        self.right_tab_btns = {}
        for _key, _text in (("run", "运行"), ("usage", "用量"),
                            ("files", "文件")):
            _lab = tk.Label(self.right_tab_bar, text=_text, bg=C.PANEL2,
                            fg=C.MUTED, font=(UI_FONT, 9, "bold"),
                            padx=px(15), pady=px(5), cursor="hand2",
                            highlightthickness=1,
                            highlightbackground=C.PANEL2)
            _lab.pack(side="left", padx=(0, px(4)))
            _lab.bind("<Button-1>",
                      lambda e, k=_key: self._right_tab_show(k))
            self.right_tab_btns[_key] = _lab
        self.right_tab_run = tk.Frame(right_col, bg=C.PANEL2)
        self.right_tab_usage = tk.Frame(right_col, bg=C.PANEL2)
        self.right_tab_files = tk.Frame(right_col, bg=C.PANEL2)

        # --- 左侧：输入区（Apple 白色输入卡片，先占底部）---
        inp = tk.Frame(left_col, bg=C.PANEL, padx=px(16), pady=px(12))
        inp.pack(fill="x", side="bottom")

        tk.Frame(inp, bg=C.BORDER, height=1).pack(fill="x", pady=(0, px(10)))
        card = tk.Frame(inp, bg=C.PEARL, highlightthickness=1,
                        highlightbackground="#d2d2d7",
                        highlightcolor=C.ACCENT, padx=px(12), pady=px(9))
        card.pack(fill="x")

        self.input = tk.Text(card, height=3, bg=C.PEARL, fg=C.TEXT,
                             relief="flat",
                             font=(UI_FONT, 11), insertbackground=C.ACCENT,
                             padx=px(4), pady=px(2), wrap="word", bd=0,
                             highlightthickness=0, width=30, undo=True,
                             selectbackground="#b3d7ff",
                             selectforeground=C.TEXT)
        self.input.pack(fill="x")
        self.input.bind("<Return>", self._on_return)
        self.input.bind("<KP_Enter>", self._on_return)
        self.input.bind("<Control-Return>", self._on_return)
        self.input.bind("<Shift-Return>", lambda e: None)
        self.input.bind("<FocusIn>", self._on_input_focus)
        self.input.bind("<FocusOut>", self._on_input_blur)

        # 卡片底部一行：左边选模型 / 上下文 / 模式，右边进度环 + 发送
        bar = tk.Frame(card, bg=C.PEARL)
        bar.pack(fill="x", pady=(px(6), 0))
        # 右侧先占位，窗口变窄时发送按钮和进度环也不会被挤掉
        right_bar = tk.Frame(bar, bg=C.PEARL)
        right_bar.pack(side="right")
        self.send_btn = RoundButton(right_bar, command=self.send, size=px(36),
                                    bg=C.PEARL,
                                    alt_command=self.stop_generation)
        self.send_btn.pack(side="right", padx=(px(6), px(1)))
        self.ctx_ring = tk.Canvas(right_bar, width=px(28), height=px(28),
                                  bg=C.PEARL, highlightthickness=0, bd=0,
                                  cursor="hand2")
        self.ctx_ring.pack(side="right", padx=(px(4), px(2)))
        self.ctx_ring.bind("<Button-1>", lambda e: self._show_context_popup())

        self.model_var = tk.StringVar(value=DEFAULT_CHAT_MODEL)
        self.model_values = [DEFAULT_CHAT_MODEL]
        self.model_btn = tk.Menubutton(
            bar, text="%s ▾" % self.model_var.get(), bg=C.PEARL, fg=C.TEXT,
            activebackground=C.HOVER, activeforeground=C.TEXT, bd=0,
            relief="flat", padx=px(10), pady=px(4), cursor="hand2",
            font=(UI_FONT, 9), anchor="w", highlightthickness=0)
        self.model_btn.pack(side="left")
        self.model_menu = tk.Menu(self.model_btn, tearoff=0, bg=C.PANEL,
                                  fg=C.TEXT, activebackground=C.ACCENT,
                                  activeforeground="#ffffff", bd=0,
                                  font=(UI_FONT, 9))
        self.model_btn.configure(menu=self.model_menu)
        self._rebuild_model_menu()
        tk.Button(bar, text="⟳", bg=C.PEARL, fg=C.MUTED, bd=0,
                  relief="flat", activebackground=C.HOVER,
                  activeforeground=C.TEXT, font=(UI_FONT, 9), cursor="hand2",
                  highlightthickness=0, padx=px(7), pady=px(3),
                  command=self.refresh_models).pack(side="left",
                                                    padx=(px(4), px(2)))

        # 当前模型的上下文长度 + 直接在这里改上下文上限
        self._ctx_cache = {}
        self._ctx_size = {}
        self.ctx_var = tk.StringVar(value="")
        self.ctx_menu_btn = tk.Menubutton(
            bar, text="上下文 ▾", bg=C.PEARL, fg=C.MUTED,
            activebackground=C.HOVER, activeforeground=C.TEXT, bd=0,
            relief="flat", padx=px(10), pady=px(4), cursor="hand2",
            font=(UI_FONT, 8), anchor="w", highlightthickness=0)
        self.ctx_menu_btn.pack(side="left", padx=(px(6), 0))
        self.ctx_menu = tk.Menu(self.ctx_menu_btn, tearoff=0, bg=C.PANEL,
                                fg=C.TEXT, activebackground=C.ACCENT,
                                activeforeground="#ffffff", bd=0,
                                font=(UI_FONT, 9),
                                postcommand=self._rebuild_ctx_menu)
        self.ctx_menu_btn.configure(menu=self.ctx_menu)

        # 模式预设胶囊（标准 / 计划 / 自动执行）
        self.mode_var = tk.StringVar(value="标准")
        self.mode_btn = tk.Menubutton(
            bar, text="标准 ▾", bg=C.PEARL, fg=C.TEXT,
            activebackground=C.HOVER, activeforeground=C.TEXT, bd=0,
            relief="flat", padx=px(10), pady=px(4), cursor="hand2",
            font=(UI_FONT, 8), anchor="w", highlightthickness=0)
        self.mode_btn.pack(side="left", padx=(px(6), 0))
        self.mode_menu = tk.Menu(self.mode_btn, tearoff=0, bg=C.PANEL,
                                 fg=C.TEXT, activebackground=C.ACCENT,
                                 activeforeground="#ffffff", bd=0,
                                 font=(UI_FONT, 9))
        for _label, _desc in (
                ("标准", "工具需确认，默认不允许执行命令"),
                ("计划", "只输出步骤，不调用任何工具"),
                ("自动执行", "自动批准工具并允许执行命令")):
            self.mode_menu.add_command(
                label="%s  ·  %s" % (_label, _desc),
                command=lambda l=_label: self._apply_preset(l))
        self.mode_btn.configure(menu=self.mode_menu)

        root.bind("<Control-Up>", lambda e: self._cycle_model(-1))
        root.bind("<Control-Down>", lambda e: self._cycle_model(1))
        root.bind("<Escape>", lambda e: self._on_escape())

        # 底部统计胶囊（点击查看会话统计 / 用量明细）
        pills = tk.Frame(inp, bg=C.PANEL)
        pills.pack(fill="x", pady=(px(7), 0))
        tk.Label(pills, text="Enter 发送 · / 命令 · Esc 停止",
                 bg=C.PANEL, fg=C.MUTED, font=(UI_FONT, 8)).pack(side="right")
        self.pill_stat_var = tk.StringVar(value="0 步 · 生成 - t/s")
        self.pill_usage_var = tk.StringVar(value="0 tok · 上下文 -")
        p1 = tk.Label(pills, textvariable=self.pill_stat_var, bg=C.PANEL2,
                      fg=C.MUTED, font=(MONO_FONT, 8), padx=px(9),
                      pady=px(3), cursor="hand2")
        p1.pack(side="left")
        p1.bind("<Button-1>", lambda e: self._show_session_stats())
        p2 = tk.Label(pills, textvariable=self.pill_usage_var, bg=C.PANEL2,
                      fg=C.MUTED, font=(MONO_FONT, 8), padx=px(9),
                      pady=px(3), cursor="hand2")
        p2.pack(side="left", padx=(px(6), 0))
        p2.bind("<Button-1>", lambda e: self.show_usage())

        # 斜杠命令：输入 / 时弹出补全列表
        self.input.bind("<KeyRelease>", self._on_input_keyrelease, add="+")
        self.input.bind("<Down>", self._slash_move_down)
        self.input.bind("<Up>", self._slash_move_up)
        self.input.bind("<Tab>", self._slash_tab)

        self._ph_text = tr("输入你的任务，或输入 / 查看命令…")
        self._ph_on = False
        self.input.tag_configure("ph", foreground="#86868b")
        self.root.after(120, self._show_placeholder)

        # --- 左侧：对话区（白色画布，克制的排版层级）---
        chat_wrap = tk.Frame(left_col, bg=C.PANEL)
        chat_wrap.pack(fill="both", expand=True, padx=1, pady=1)

        self.chat = tk.Text(chat_wrap, bg=C.PANEL, fg=C.TEXT, relief="flat",
                            wrap="word", font=(UI_FONT, 11), padx=px(22),
                            pady=px(18), insertbackground=C.ACCENT,
                            selectbackground="#b3d7ff",
                            selectforeground=C.TEXT, spacing1=3, spacing3=6,
                            state="disabled", bd=0, highlightthickness=0,
                            height=8)
        self.chat.pack(side="left", fill="both", expand=True)

        sb = ttk.Scrollbar(chat_wrap, orient="vertical", command=self.chat.yview)
        sb.pack(side="right", fill="y", padx=(0, 4), pady=4)
        self.chat.configure(yscrollcommand=sb.set)

        self.chat.tag_configure("role_user", foreground=C.ACCENT,
                                font=(UI_FONT, 10, "bold"), spacing1=14,
                                spacing3=4)
        self.chat.tag_configure("role_agent", foreground=C.TEXT,
                                font=(UI_FONT, 10, "bold"), spacing1=14,
                                spacing3=4)
        self.chat.tag_configure("role_sys", foreground=C.ACCENT,
                                font=(UI_FONT, 10, "bold"), spacing1=14,
                                spacing3=4)
        self.chat.tag_configure("body", foreground=C.TEXT,
                                font=(UI_FONT, 11), spacing1=3, spacing3=6)
        self.chat.tag_configure("tool", foreground=C.ACCENT,
                                font=(MONO_FONT, 9), spacing1=4)
        self.chat.tag_configure("tool_res", foreground=C.MUTED,
                                font=(MONO_FONT, 9))
        self.chat.tag_configure("tool_ok", foreground=C.GREEN,
                                font=(MONO_FONT, 9))
        self.chat.tag_configure("tool_bad", foreground=C.RED,
                                font=(MONO_FONT, 9))
        self.chat.tag_configure("think", foreground=C.MUTED,
                                font=(UI_FONT, 9), spacing1=6)
        self.chat.tag_configure("think_body", foreground="#86868b",
                                font=(UI_FONT, 9), lmargin1=14, lmargin2=14)
        self.chat.tag_configure("metric", foreground=C.MUTED,
                                font=(MONO_FONT, 9), spacing3=8)
        self.chat.tag_configure("err", foreground=C.RED,
                                font=(UI_FONT, 10))
        self.chat.tag_configure("hint", foreground=C.MUTED,
                                font=(UI_FONT, 10), spacing1=2, spacing3=3)
        # Markdown 样式：创建在 body 之后，优先级更高
        self.chat.tag_configure("md_bold", foreground=C.TEXT,
                                font=(UI_FONT, 11, "bold"))
        self.chat.tag_configure("md_inline_code", foreground=C.TEXT,
                                background=C.PANEL2, font=(MONO_FONT, 10))
        self.chat.tag_configure("md_code", foreground=C.TEXT,
                                background=C.PANEL2, font=(MONO_FONT, 9),
                                lmargin1=14, lmargin2=14,
                                spacing1=2, spacing3=2)
        self.chat.tag_configure("md_h1", foreground=C.TEXT,
                                font=(UI_FONT, 16, "bold"),
                                spacing1=12, spacing3=5)
        self.chat.tag_configure("md_h2", foreground=C.TEXT,
                                font=(UI_FONT, 14, "bold"),
                                spacing1=10, spacing3=4)
        self.chat.tag_configure("md_h3", foreground=C.TEXT,
                                font=(UI_FONT, 12, "bold"),
                                spacing1=8, spacing3=3)
        self.chat.tag_configure("md_li", lmargin1=20, lmargin2=20)
        self.chat.tag_configure("md_quote", foreground=C.MUTED,
                                lmargin1=16, lmargin2=16)
        self._build_chat_menu()

        # --- 右侧：硬件占用（白色卡片 + 发丝边）
        hw = tk.Frame(self.right_tab_run, bg=C.PANEL, padx=px(14), pady=px(12),
                      highlightthickness=1, highlightbackground=C.BORDER)
        hw.pack(fill="x", padx=px(8), pady=(0, px(8)))

        tk.Label(hw, text="硬件占用", bg=C.PANEL, fg=C.TEXT,
                 font=(UI_FONT, 11, "bold")).grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, px(4)))

        self.hw_widgets = {}
        hw_rows = [("cpu", "CPU", "#0066cc"), ("ram", "内存", "#4f94e8"),
                   ("gpu", "GPU", "#8fbdf0")]
        for i, (key, text, color) in enumerate(hw_rows, start=1):
            tk.Label(hw, text=text, bg=C.PANEL, fg=C.MUTED,
                     font=(UI_FONT, 9)).grid(row=i, column=0, sticky="w",
                                            pady=px(4))
            bar = tk.Canvas(hw, height=px(8), bg=C.TRACK,
                            highlightthickness=0, bd=0)
            bar.grid(row=i, column=1, sticky="ew", padx=px(10))
            var = tk.StringVar(value="-")
            tk.Label(hw, textvariable=var, bg=C.PANEL, fg=C.TEXT,
                     font=(MONO_FONT, 8), width=16, anchor="e").grid(
                row=i, column=2, sticky="e")
            self.hw_widgets[key] = {"bar": bar, "var": var, "color": color,
                                    "pct": 0.0}

        hw.columnconfigure(1, weight=1)
        self.hw_note = tk.StringVar(value="采样中…")
        tk.Label(hw, textvariable=self.hw_note, bg=C.PANEL, fg=C.MUTED,
                 font=(UI_FONT, 8), anchor="w").grid(
            row=4, column=0, columnspan=3, sticky="w", pady=(px(6), 0))

        # --- 右侧：运行指标（白色卡片）
        card = tk.Frame(self.right_tab_run, bg=C.PANEL, padx=px(14),
                        pady=px(12), highlightthickness=1,
                        highlightbackground=C.BORDER)
        card.pack(fill="x", padx=px(8), pady=(0, px(8)))

        tk.Label(card, text="运行指标", bg=C.PANEL, fg=C.TEXT,
                 font=(UI_FONT, 11, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, px(4)))

        self.stat_vars = {}
        rows = [
            ("turns", "轮次"), ("total_tok", "本轮合计"),
            ("in", "本轮输入"), ("out", "本轮输出"),
            ("avg_tok", "平均每轮"), ("last_dec", "最近生成"),
            ("avg_dec", "平均生成"), ("last_sec", "最近耗时"),
        ]
        for i, (key, text) in enumerate(rows):
            cell = tk.Frame(card, bg=C.PANEL)
            cell.grid(row=1 + i // 2, column=i % 2, sticky="ew", pady=px(2))
            tk.Label(cell, text=text, bg=C.PANEL, fg=C.MUTED,
                     font=(UI_FONT, 8)).pack(side="left")
            var = tk.StringVar(value="-")
            self.stat_vars[key] = var
            tk.Label(cell, textvariable=var, bg=C.PANEL, fg=C.TEXT,
                     font=(MONO_FONT, 9, "bold")).pack(side="right",
                                                      padx=(px(4), px(8)))
        card.columnconfigure(0, weight=1)
        card.columnconfigure(1, weight=1)

        # 用量明细：白色卡片
        usage_card = tk.Frame(self.right_tab_usage, bg=C.PANEL,
                              padx=px(12), pady=px(10),
                              highlightthickness=1,
                              highlightbackground=C.BORDER)

        uhead = tk.Frame(usage_card, bg=C.PANEL)
        uhead.pack(fill="x")
        tk.Label(uhead, text="用量明细", bg=C.PANEL, fg=C.TEXT,
                 font=(UI_FONT, 11, "bold")).pack(side="left")
        self.usage_total_var = tk.StringVar(value="合计 -")
        tk.Label(uhead, textvariable=self.usage_total_var, bg=C.PANEL,
                 fg=C.MUTED, font=(UI_FONT, 8)).pack(side="right")

        # 按模型累计：总 token + 平均生成/预填充速度
        self.model_usage_vars = []
        self.model_usage_labels = []
        self._model_line_cands = []
        for _ in range(2):
            var = tk.StringVar(value="")
            self.model_usage_vars.append(var)
            lab = tk.Label(usage_card, textvariable=var, bg=C.PANEL,
                           fg=C.MUTED, font=(MONO_FONT, 8), anchor="w")
            lab.pack(fill="x")
            self.model_usage_labels.append(lab)
        usage_card.bind("<Configure>",
                        lambda e: self.root.after_idle(self._apply_model_lines))

        ucols = ("time", "model", "pin", "pout", "speed")
        utitles = {"time": "时间", "model": "模型", "pin": "输入",
                   "pout": "输出", "speed": "生成"}
        uwidth = {"time": px(46), "model": px(120), "pin": px(48),
                  "pout": px(44), "speed": px(48)}
        ubox = tk.Frame(usage_card, bg=C.PANEL)
        ubox.pack(fill="x", pady=(px(6), 0))
        self.usage_tree = ttk.Treeview(ubox, columns=ucols, show="headings",
                                       height=2, style="Mini.Treeview")
        for c in ucols:
            self.usage_tree.heading(c, text=utitles[c], anchor="w")
            self.usage_tree.column(c, width=uwidth[c],
                                   anchor="w" if c == "model" else "center",
                                   stretch=(c == "model"))
        usb = ttk.Scrollbar(ubox, orient="vertical",
                            command=self.usage_tree.yview)
        self.usage_tree.configure(yscrollcommand=usb.set)
        self.usage_tree.pack(side="left", fill="x", expand=True)
        usb.pack(side="right", fill="y")

        # 本次对话用量（白色卡片）
        conv_card = tk.Frame(self.right_tab_usage, bg=C.PANEL, padx=px(14),
                             pady=px(12), highlightthickness=1,
                             highlightbackground=C.BORDER)
        conv_card.pack(fill="x", padx=px(8), pady=(0, px(8)))
        usage_card.pack(fill="x", padx=px(8), pady=(0, px(8)))

        tk.Label(conv_card, text="本次对话用量", bg=C.PANEL, fg=C.TEXT,
                 font=(UI_FONT, 11, "bold")).pack(anchor="w")
        total_row = tk.Frame(conv_card, bg=C.PANEL)
        total_row.pack(anchor="w", pady=(px(2), 0))
        self.conv_total_var = tk.StringVar(value="0")
        tk.Label(total_row, textvariable=self.conv_total_var, bg=C.PANEL,
                 fg=C.ACCENT, font=(MONO_FONT, 20, "bold")).pack(side="left")
        tk.Label(total_row, text=" tok", bg=C.PANEL, fg=C.MUTED,
                 font=(UI_FONT, 9)).pack(side="left", pady=(px(6), 0))
        self.conv_sub_var = tk.StringVar(value="输入 - · 输出 - · 0 轮")
        tk.Label(conv_card, textvariable=self.conv_sub_var, bg=C.PANEL,
                 fg=C.MUTED, font=(MONO_FONT, 8)).pack(anchor="w")

        self.ctx_bar = tk.Canvas(conv_card, height=px(6), bg=C.TRACK,
                                 highlightthickness=0, bd=0)
        self.ctx_bar.pack(fill="x", pady=(px(10), px(4)))
        self.ctx_bar.bind("<Configure>", lambda e: self._draw_ctx_bar())
        self.ctx_text_var = tk.StringVar(value="上下文占用 -")
        tk.Label(conv_card, textvariable=self.ctx_text_var, bg=C.PANEL,
                 fg=C.MUTED, font=(UI_FONT, 8)).pack(anchor="w")

        tk.Frame(conv_card, bg=C.BORDER, height=1).pack(
            fill="x", pady=(px(9), px(5)))

        self.conv_rows = {}
        for key, text in (("avg_turn", "平均每轮"), ("last_tok", "最近一轮"),
                          ("avg_dec", "平均生成"), ("avg_pre", "平均预填充")):
            row = tk.Frame(conv_card, bg=C.PANEL)
            row.pack(fill="x", pady=px(2))
            tk.Label(row, text=text, bg=C.PANEL, fg=C.MUTED,
                     font=(UI_FONT, 8)).pack(side="left")
            var = tk.StringVar(value="-")
            self.conv_rows[key] = var
            tk.Label(row, textvariable=var, bg=C.PANEL, fg=C.TEXT,
                     font=(MONO_FONT, 9, "bold")).pack(side="right")

        # 快捷操作提示（白色小卡片）
        tips = tk.Frame(self.right_tab_run, bg=C.PANEL, padx=px(12),
                        pady=px(9), highlightthickness=1,
                        highlightbackground=C.BORDER)
        tips.pack(fill="x", padx=px(8), pady=(0, px(8)))
        tk.Label(tips, text="右键聊天：复制 / 重生成 / 导出 · Ctrl+R 重生成",
                 bg=C.PANEL, fg=C.MUTED, font=(UI_FONT, 8), anchor="w",
                 justify="left", wraplength=px(300)).pack(fill="x")

        # Apple 式安静脚注：强调本地与隐私
        privacy = tk.Frame(self.right_tab_run, bg=C.PANEL2, padx=px(14),
                           pady=px(4))
        privacy.pack(fill="x", padx=px(8), pady=(px(2), px(10)))
        tk.Label(privacy,
                 text="所有对话、知识库与文件均留在本机 · 由 Ollama 本地推理",
                 bg=C.PANEL2, fg=C.MUTED, font=(UI_FONT, 8),
                 justify="left", anchor="w",
                 wraplength=px(310)).pack(fill="x")

        # 右栏「文件」页签：项目文件树
        self._build_files_tab(self.right_tab_files)
        self._right_tab_show("run")

        # 底部状态栏（parchment footer + 顶部发丝线）
        footer = tk.Frame(root, bg=C.BG)
        footer.pack(fill="x")
        tk.Frame(footer, bg=C.BORDER, height=1).pack(fill="x")
        bar = tk.Frame(footer, bg=C.BG, padx=px(18), pady=px(7))
        bar.pack(fill="x")
        self.status_bar = footer
        self.status_var = tk.StringVar(value="就绪")
        tk.Label(bar, textvariable=self.status_var, bg=C.BG, fg=C.MUTED,
                 font=(UI_FONT, 9), anchor="w").pack(side="left")
        self.ollama_var = tk.StringVar(value="Ollama：检测中…")
        tk.Label(bar, textvariable=self.ollama_var, bg=C.BG, fg=C.MUTED,
                 font=(UI_FONT, 9)).pack(side="right")

        self._build_settings_page()
        self._build_kb_page()

        self.root.bind("<Control-l>", lambda e: self.clear_chat())

        self._refresh_session_box()
        if len(self.history) > 1:
            self.append("对话项目「%s」· 已恢复 %d 条记录\n"
                        % (self.session_name, len(self.history) - 1), "role_sys")
            self._render_history()
            self.append("（左侧「会话」列表可切换 / 新建 / 搜索会话）\n", "hint")
        else:
            self.append("欢迎使用 %s\n" % APP_NAME, "role_sys")
            self.append("先点上方「选择代码项目」定好目录，再输入指令。例如：\n"
                        "  · 帮我打开 VS，新建一个 sort_demo 项目，写个冒泡排序并加注释\n"
                        "  · 打开 WPS，帮我写一份 300 字的自我介绍文档\n"
                        "  · 在项目里新建 hello.c，写一个冒泡排序并加注释\n"
                        "  · 把 main.c 里的 printf 改成 puts\n"
                        "  · 帮我截个屏，看看屏幕上有什么\n"
                        "左侧「工作区」切换会话 / 编辑记忆，右键会话可置顶、重命名、删除。\n"
                        "输入 / 可弹出斜杠命令（/help 查看全部）；点上下文进度环看 token 构成。\n"
                        "右侧「运行 / 用量 / 文件」页签可看硬件、Token 用量和项目文件树。\n"
                        "右键对话区可复制 / 重新生成 / 导出对话；Ctrl+R 直接重生成。\n"
                        "选择「计划」模式后它只给方案不动手；改文件前会弹出 diff 让你确认。\n",
                        "hint")

        self.usage_rows = self._load_usage_rows()
        self._refresh_usage_panel()
        self._refresh_conv_card()
        self._sync_mode_label()

    # ---------------- DSH 风格右栏页签：运行 / 用量 / 文件

    def _right_sync_scroll(self):
        try:
            cv = self.right_canvas
            cv.itemconfigure(self._right_win, width=cv.winfo_width())
            cv.configure(scrollregion=cv.bbox("all"))
        except Exception:
            pass

    def _right_tab_show(self, key):
        self.right_tab = key
        for k, frame in (("run", getattr(self, "right_tab_run", None)),
                         ("usage", getattr(self, "right_tab_usage", None)),
                         ("files", getattr(self, "right_tab_files", None))):
            if frame is None:
                continue
            if k == key:
                frame.pack(fill="x")
            else:
                frame.pack_forget()
        for k, btn in getattr(self, "right_tab_btns", {}).items():
            on = (k == key)
            btn.configure(bg=C.PANEL if on else C.PANEL2,
                          fg=C.TEXT if on else C.MUTED,
                          highlightbackground=C.BORDER if on else C.PANEL2)
        if key == "files":
            self._refresh_file_tree()
        self.root.after(60, self._right_sync_scroll)

    def _build_files_tab(self, parent):
        tk, ttk = self.tk, self.ttk
        s = self.scale

        def px(v):
            return int(v * s)

        top = tk.Frame(parent, bg=C.PANEL2, padx=px(12), pady=px(8))
        top.pack(fill="x", padx=px(8), pady=(0, px(2)))
        tk.Label(top, text="项目文件", bg=C.PANEL2, fg=C.TEXT,
                 font=(UI_FONT, 11, "bold")).pack(side="left")
        tk.Button(top, text="⟳", bg=C.PANEL2, fg=C.ACCENT, bd=0,
                  relief="flat", activebackground=C.PANEL2,
                  activeforeground=C.ACCENT_HOVER, font=(UI_FONT, 10),
                  cursor="hand2", highlightthickness=0,
                  padx=px(8), command=self._refresh_file_tree).pack(side="right")
        tk.Button(top, text="打开目录", bg=C.PANEL2, fg=C.ACCENT, bd=0,
                  relief="flat", activebackground=C.PANEL2,
                  activeforeground=C.ACCENT_HOVER, font=(UI_FONT, 9),
                  cursor="hand2", highlightthickness=0,
                  padx=px(8),
                  command=self._open_project_dir).pack(side="right",
                                                       padx=(0, px(4)))
        self.file_tree_note = tk.StringVar(value="选择项目目录后显示文件")
        tk.Label(parent, textvariable=self.file_tree_note, bg=C.PANEL2,
                 fg=C.MUTED, font=(UI_FONT, 8), anchor="w", justify="left",
                 wraplength=px(310)).pack(fill="x", padx=px(14))
        box = tk.Frame(parent, bg=C.PANEL, padx=px(8), pady=px(6),
                       highlightthickness=1, highlightbackground=C.BORDER)
        box.pack(fill="x", padx=px(8), pady=(px(6), px(12)))
        self.file_tree = ttk.Treeview(box, show="tree", columns=("size",),
                                      height=16, style="Mini.Treeview")
        self.file_tree.heading("#0", text="名称", anchor="w")
        self.file_tree.heading("size", text="大小", anchor="e")
        self.file_tree.column("#0", width=px(205), stretch=True)
        self.file_tree.column("size", width=px(62), anchor="e",
                              stretch=False)
        fsb = ttk.Scrollbar(box, orient="vertical",
                            command=self.file_tree.yview)
        self.file_tree.configure(yscrollcommand=fsb.set)
        self.file_tree.pack(side="left", fill="both", expand=True)
        fsb.pack(side="right", fill="y")
        self.file_tree.bind("<<TreeviewOpen>>", self._file_tree_expand)
        self.file_tree.bind("<Double-1>", self._file_tree_open)
        self._file_tree_nodes = {}

    def _open_project_dir(self):
        if PROJECT_DIR and os.path.isdir(PROJECT_DIR):
            try:
                os.startfile(PROJECT_DIR)
                self.status_var.set("已打开项目目录：%s" % PROJECT_DIR)
                return
            except Exception:
                pass
        self.open_log()

    @staticmethod
    def _fmt_size(n):
        try:
            n = float(n)
        except Exception:
            return "-"
        for unit in ("B", "KB", "MB", "GB"):
            if n < 1024 or unit == "GB":
                return ("%d %s" % (n, unit)) if unit == "B" else (
                    "%.1f %s" % (n, unit))
            n /= 1024.0
        return "-"

    def _refresh_file_tree(self):
        tree = getattr(self, "file_tree", None)
        if tree is None:
            return
        try:
            tree.delete(*tree.get_children())
        except Exception:
            pass
        self._file_tree_nodes = {}
        if not PROJECT_DIR or not os.path.isdir(PROJECT_DIR):
            self.file_tree_note.set(
                "未选择项目目录。点上方「选择代码项目」，双击文件可用 VS Code 打开。")
            return
        self.file_tree_note.set("双击文件用 VS Code 打开，点 ▸ 展开文件夹 · %s"
                                % PROJECT_DIR)
        try:
            entries = sorted(
                os.listdir(PROJECT_DIR),
                key=lambda x: (not os.path.isdir(os.path.join(PROJECT_DIR, x)),
                               x.lower()))
        except Exception as exc:
            self.file_tree_note.set("读取目录失败：%s" % exc)
            return
        shown = 0
        for name in entries:
            if name.startswith(".") or name in ("__pycache__", "node_modules",
                                                ".git"):
                continue
            path = os.path.join(PROJECT_DIR, name)
            iid = "p:" + path
            if os.path.isdir(path):
                tree.insert("", "end", iid=iid, text=name, values=("",),
                            open=False)
                tree.insert(iid, "end", iid=iid + "::__dummy", text="…")
            else:
                try:
                    sz = os.path.getsize(path)
                except Exception:
                    sz = 0
                tree.insert("", "end", iid=iid, text=name,
                            values=(self._fmt_size(sz),))
            self._file_tree_nodes[iid] = path
            shown += 1
            if shown >= 200:
                break
        if not shown:
            self.file_tree_note.set("项目目录是空的：%s" % PROJECT_DIR)
        self.root.after(40, self._right_sync_scroll)

    def _file_tree_expand(self, _event=None):
        tree = getattr(self, "file_tree", None)
        if tree is None:
            return
        iid = tree.focus()
        path = getattr(self, "_file_tree_nodes", {}).get(iid)
        if not path or not os.path.isdir(path):
            return
        kids = tree.get_children(iid)
        if not (len(kids) == 1 and str(kids[0]).endswith("::__dummy")):
            return
        for k in kids:
            tree.delete(k)
        try:
            entries = sorted(
                os.listdir(path),
                key=lambda x: (not os.path.isdir(os.path.join(path, x)),
                               x.lower()))
        except Exception:
            return
        n = 0
        for name in entries:
            if name.startswith(".") or name in ("__pycache__", "node_modules",
                                                ".git"):
                continue
            cp = os.path.join(path, name)
            ciid = iid + "/" + name
            if os.path.isdir(cp):
                tree.insert(iid, "end", iid=ciid, text=name, values=("",),
                            open=False)
                tree.insert(ciid, "end", iid=ciid + "::__dummy", text="…")
            else:
                try:
                    sz = os.path.getsize(cp)
                except Exception:
                    sz = 0
                tree.insert(iid, "end", iid=ciid, text=name,
                            values=(self._fmt_size(sz),))
            self._file_tree_nodes[ciid] = cp
            n += 1
            if n >= 200:
                break

    def _file_tree_open(self, event=None):
        tree = getattr(self, "file_tree", None)
        if tree is None:
            return
        iid = tree.identify_row(event.y) if event is not None else tree.focus()
        path = getattr(self, "_file_tree_nodes", {}).get(iid)
        if not path or not os.path.isfile(path):
            return
        self._open_file_external(path)

    def _open_file_external(self, path):
        code = find_vscode()
        flags = 0x08000000 if os.name == "nt" else 0
        try:
            if code:
                subprocess.Popen('"%s" "%s"' % (code, path), shell=True,
                                 creationflags=flags)
                self.status_var.set("已在 VS Code 打开：%s"
                                    % os.path.basename(path))
            else:
                os.startfile(path)
                self.status_var.set("已打开：%s" % os.path.basename(path))
        except Exception as exc:
            self.status_var.set("打开失败：%s" % exc)

    # ---------------- DSH 风格输入区：模式预设 / 斜杠命令 / 上下文进度环

    def _apply_preset(self, name):
        if name == "计划":
            plan, shell, auto = True, False, False
        elif name == "自动执行":
            plan, shell, auto = False, True, True
        else:
            plan, shell, auto = False, False, False
        self.plan_var.set(plan)
        self.shell_var.set(shell)
        self.auto_var.set(auto)
        GATE.auto_all = bool(auto)
        self.mode_var.set(name)
        try:
            self.mode_btn.configure(text="%s ▾" % name)
        except Exception:
            pass
        msgs = {"标准": "标准模式：工具操作前会确认",
                "计划": "计划模式：只输出步骤，不执行工具",
                "自动执行": "自动执行模式：自动批准工具并允许执行命令"}
        self.status_var.set(msgs.get(name, name))

    def _sync_mode_label(self):
        try:
            plan = bool(self.plan_var.get())
            shell = bool(self.shell_var.get())
            auto = bool(self.auto_var.get())
            if (plan, shell, auto) == (False, False, False):
                name = "标准"
            elif (plan, shell, auto) == (True, False, False):
                name = "计划"
            elif (plan, shell, auto) == (False, True, True):
                name = "自动执行"
            else:
                name = "自定义"
            self.mode_var.set(name)
            self.mode_btn.configure(text="%s ▾" % name)
        except Exception:
            pass

    def _on_escape(self):
        if self._slash_visible():
            self._slash_hide()
            return
        self.stop_generation()

    def _slash_commands(self):
        return [
            ("/new", "新建对话"),
            ("/clear", "清空当前聊天记录"),
            ("/plan", "切换计划模式"),
            ("/auto", "切换自动批准工具"),
            ("/shell", "切换允许执行命令"),
            ("/kb", "打开知识库"),
            ("/usage", "查看 Token 用量明细"),
            ("/ctx", "查看上下文构成"),
            ("/export", "导出当前对话为 Markdown"),
            ("/model", "切换模型：/model 模型名"),
            ("/settings", "打开设置"),
            ("/help", "显示所有斜杠命令"),
        ]

    def _on_input_keyrelease(self, event=None):
        try:
            if event is not None and event.keysym in (
                    "Return", "KP_Enter", "Escape", "Down", "Up", "Tab"):
                return
        except Exception:
            pass
        self._slash_update()

    def _slash_visible(self):
        win = getattr(self, "slash_win", None)
        try:
            return bool(win is not None and win.winfo_exists()
                        and win.winfo_ismapped())
        except Exception:
            return False

    def _slash_update(self):
        try:
            if getattr(self, "_ph_on", False):
                self._slash_hide()
                return
            text = self.input.get("1.0", "end-1c")
        except Exception:
            return
        if (not text.startswith("/") or "\n" in text
                or " " in text.strip() or len(text) > 24):
            self._slash_hide()
            return
        q = text.strip().lower()
        items = [(c, d) for c, d in self._slash_commands() if c.startswith(q)]
        if not items:
            self._slash_hide()
            return
        self._slash_show(items)

    def _slash_show(self, items):
        try:
            if getattr(self, "slash_win", None) is None:
                win = self.tk.Toplevel(self.root)
                win.withdraw()
                win.overrideredirect(True)
                win.configure(bg=C.BORDER)
                try:
                    win.attributes("-topmost", True)
                except Exception:
                    pass
                lb = self.tk.Listbox(
                    win, bg=C.PANEL, fg=C.TEXT, bd=0,
                    highlightthickness=0, activestyle="none",
                    selectbackground=C.ACCENT, selectforeground="#ffffff",
                    font=(UI_FONT, 10), width=46, height=4,
                    exportselection=False)
                lb.pack(padx=1, pady=1)
                lb.bind("<ButtonRelease-1>", self._slash_click)
                self.slash_win = win
                self.slash_list = lb
                self._slash_items = []
            lb = self.slash_list
            lb.delete(0, "end")
            self._slash_items = list(items)
            for cmd, desc in items:
                lb.insert("end", "  %-10s %s" % (cmd, desc))
            lb.configure(height=min(8, max(1, len(items))))
            lb.selection_clear(0, "end")
            lb.selection_set(0)
            win = self.slash_win
            win.update_idletasks()
            w = lb.winfo_reqwidth() + 2
            h = lb.winfo_reqheight() + 2
            x = self.input.winfo_rootx()
            y = self.input.winfo_rooty() - h - 6
            win.geometry("%dx%d+%d+%d" % (w, h, x, max(0, y)))
            win.deiconify()
            win.lift()
        except Exception:
            pass

    def _slash_hide(self):
        win = getattr(self, "slash_win", None)
        if win is not None:
            try:
                win.withdraw()
            except Exception:
                pass

    def _slash_click(self, event=None):
        lb = getattr(self, "slash_list", None)
        if lb is None:
            return
        try:
            idx = lb.nearest(event.y)
            if idx < 0 or idx >= len(self._slash_items):
                return
            cmd = self._slash_items[idx][0]
        except Exception:
            return
        self._slash_hide()
        if cmd == "/model":
            self._set_input_text("/model ")
            return
        self._execute_slash(cmd)

    def _slash_move(self, delta):
        if not self._slash_visible():
            return None
        lb = self.slash_list
        n = lb.size()
        if n <= 0:
            return "break"
        sel = lb.curselection()
        idx = (sel[0] + delta) % n if sel else 0
        lb.selection_clear(0, "end")
        lb.selection_set(idx)
        lb.see(idx)
        return "break"

    def _slash_move_down(self, event=None):
        return self._slash_move(1)

    def _slash_move_up(self, event=None):
        return self._slash_move(-1)

    def _slash_tab(self, event=None):
        if not self._slash_visible():
            return None
        self._slash_accept()
        return "break"

    def _slash_accept(self):
        lb = getattr(self, "slash_list", None)
        if lb is None or not self._slash_items:
            return
        sel = lb.curselection()
        idx = sel[0] if sel else 0
        if idx < 0 or idx >= len(self._slash_items):
            return
        cmd = self._slash_items[idx][0]
        self._slash_hide()
        if cmd == "/model":
            self._set_input_text("/model ")
        else:
            self._execute_slash(cmd)

    def _set_input_text(self, txt):
        try:
            self._hide_placeholder()
            self.input.delete("1.0", "end")
            self.input.insert("1.0", txt)
            self.input.configure(fg=C.TEXT)
            self.input.focus_set()
            self.input.mark_set("insert", "end")
        except Exception:
            pass

    def _execute_slash(self, cmd):
        try:
            self._hide_placeholder()
            self.input.delete("1.0", "end")
            self.input.configure(fg=C.TEXT)
            self._drafts.pop(self.session_id, None)
            self._handle_slash(cmd)
            self.input.focus_set()
        except Exception:
            pass

    def _handle_slash(self, text):
        text = (text or "").strip()
        if not text.startswith("/"):
            return False
        parts = text.split(None, 1)
        cmd = parts[0].lower()
        arg = parts[1].strip() if len(parts) > 1 else ""
        if cmd == "/model":
            if not arg:
                self.append("当前模型：%s\n可选模型：%s\n" % (
                    self.model_var.get(), "、".join(self.model_values)),
                    "hint")
            else:
                hit = next((m for m in self.model_values
                            if m.lower() == arg.lower()
                            or arg.lower() in m.lower()), None)
                if hit:
                    self._pick_model(hit)
                    self.append("已切换模型：%s\n" % hit, "hint")
                else:
                    self.append("没找到模型「%s」，可选：%s\n" % (
                        arg, "、".join(self.model_values)), "err")
            return True
        if cmd == "/help":
            self.append("斜杠命令\n", "role_sys")
            for c, d in self._slash_commands():
                self.append("  %-9s %s\n" % (c, d), "hint")
            self.append("\n", "body")
            return True
        if cmd == "/new":
            self._new_session()
            return True
        if cmd == "/clear":
            self.clear_chat()
            return True
        if cmd in ("/plan", "/auto", "/shell"):
            key = cmd[1:]
            var = {"plan": self.plan_var, "auto": self.auto_var,
                   "shell": self.shell_var}[key]
            var.set(not bool(var.get()))
            if key == "plan":
                self._on_plan_toggle()
            elif key == "auto":
                self._on_auto_toggle()
            else:
                self._on_shell_toggle()
            self.status_var.set("已切换：%s" % self.mode_var.get())
            return True
        if cmd == "/kb":
            self.toggle_kb()
            return True
        if cmd == "/settings":
            self.toggle_settings()
            return True
        if cmd == "/usage":
            self.show_usage()
            return True
        if cmd == "/ctx":
            self._show_context_popup()
            return True
        if cmd == "/export":
            self.export_chat()
            return True
        self.append("未知命令 %s，输入 /help 查看全部命令\n" % cmd, "hint")
        return True

    # ---------------- 上下文进度环 / 会话统计弹窗

    @staticmethod
    def _tok_est(text):
        try:
            s = str(text or "")
        except Exception:
            return 0
        non = sum(1 for ch in s if ord(ch) > 127)
        return int(non * 1.05 + max(0, len(s) - non) / 4.0) + 1

    def _ctx_breakdown(self):
        sys_prompt = ""
        try:
            sys_prompt = self._system_prompt()
        except Exception:
            pass
        tools_txt = ""
        try:
            specs = tool_specs(bool(self.shell_var.get()))
            tools_txt = json.dumps(specs, ensure_ascii=False)
        except Exception:
            pass
        hist_txt = ""
        try:
            for m in self.history[1:]:
                if isinstance(m, dict):
                    c = m.get("content")
                    if isinstance(c, str):
                        hist_txt += c
                    for tc in (m.get("tool_calls") or []):
                        try:
                            hist_txt += json.dumps(tc, ensure_ascii=False)
                        except Exception:
                            pass
        except Exception:
            pass
        sys_t = self._tok_est(sys_prompt)
        tool_t = self._tok_est(tools_txt)
        hist_t = self._tok_est(hist_txt)
        est_total = max(1, sys_t + tool_t + hist_t)
        actual = int(getattr(self, "_ctx_used", 0) or 0)
        if actual > 0:
            scale = actual / float(est_total)
            sys_t = int(round(sys_t * scale))
            tool_t = int(round(tool_t * scale))
            hist_t = max(0, actual - sys_t - tool_t)
        else:
            actual = est_total
        return {"total": max(actual, sys_t + tool_t + hist_t),
                "system": sys_t, "tools": tool_t, "history": hist_t}

    def _draw_ctx_ring(self):
        cv = getattr(self, "ctx_ring", None)
        if cv is None:
            return
        try:
            w = cv.winfo_width() or int(28 * self.scale)
            h = cv.winfo_height() or int(28 * self.scale)
            cv.delete("all")
            pad = 3
            cv.create_oval(pad, pad, w - pad, h - pad, outline=C.TRACK,
                           width=3)
            ratio = 0.0
            if getattr(self, "_ctx_max", 0):
                ratio = max(0.0, min(1.0, self._ctx_used
                                     / float(self._ctx_max)))
            col = C.ACCENT if ratio < 0.75 else (
                C.ORANGE if ratio < 0.9 else C.RED)
            if ratio > 0:
                cv.create_arc(pad, pad, w - pad, h - pad, start=90,
                              extent=-359.9 * ratio, style="arc",
                              outline=col, width=3)
            if ratio > 0:
                cv.create_text(w / 2, h / 2, text="%d" % int(round(ratio * 100)),
                               fill=C.MUTED, font=(MONO_FONT, 6))
        except Exception:
            pass

    def _close_ctx_popup(self):
        win = getattr(self, "_ctx_pop", None)
        if win is not None:
            try:
                win.destroy()
            except Exception:
                pass
        self._ctx_pop = None

    def _maybe_close_ctx_popup(self):
        win = getattr(self, "_ctx_pop", None)
        if win is None:
            return
        try:
            if not win.winfo_exists():
                self._ctx_pop = None
                return
            if win.focus_displayof() is None:
                self._close_ctx_popup()
        except Exception:
            self._close_ctx_popup()

    def _show_context_popup(self):
        if getattr(self, "_ctx_pop", None) is not None:
            self._close_ctx_popup()
            return
        tk = self.tk
        s = self.scale

        def px(v):
            return int(v * s)

        b = self._ctx_breakdown()
        total = b["total"]
        ctx_max = getattr(self, "_ctx_max", 0) or 0
        win = tk.Toplevel(self.root)
        win.overrideredirect(True)
        win.configure(bg=C.BORDER)
        try:
            win.attributes("-topmost", True)
        except Exception:
            pass
        inner = tk.Frame(win, bg=C.PANEL, padx=px(16), pady=px(14))
        inner.pack(padx=1, pady=1)
        tk.Label(inner, text="上下文用量", bg=C.PANEL, fg=C.TEXT,
                 font=(UI_FONT, 12, "bold")).pack(anchor="w")
        real_used = int(getattr(self, "_ctx_used", 0) or 0)
        used = real_used or total
        if ctx_max and real_used:
            pct = min(100.0, used * 100.0 / ctx_max)
            head = "已用 %s / 上限 %s · %.0f%%" % (
                self._fmt_speed(used), self._fmt_ctx(ctx_max), pct)
        elif ctx_max:
            pct = min(100.0, used * 100.0 / ctx_max)
            head = "预计首次请求 %s / 上限 %s · %.0f%%" % (
                self._fmt_speed(used), self._fmt_ctx(ctx_max), pct)
        else:
            head = "预计 %s token（上限解析中）" % self._fmt_speed(used)
        tk.Label(inner, text=head, bg=C.PANEL, fg=C.MUTED,
                 font=(MONO_FONT, 8)).pack(anchor="w",
                                           pady=(px(3), px(10)))
        bar_w = px(280)
        cv = tk.Canvas(inner, width=bar_w, height=px(10), bg=C.TRACK,
                       highlightthickness=0, bd=0)
        cv.pack(fill="x")
        segs = [("系统提示词", b["system"], C.ACCENT),
                ("工具定义", b["tools"], "#5aa7f0"),
                ("对话消息", b["history"], "#a7c8ee")]
        denom = max(1, sum(x[1] for x in segs))
        x0 = 0.0
        for _name, val, col in segs:
            wseg = bar_w * val / float(denom)
            if wseg > 0.5:
                cv.create_rectangle(x0, 0, x0 + wseg, px(10),
                                    fill=col, outline="")
                x0 += wseg
        for name, val, col in segs:
            row = tk.Frame(inner, bg=C.PANEL)
            row.pack(fill="x", pady=px(2))
            tk.Label(row, text="■", bg=C.PANEL, fg=col,
                     font=(UI_FONT, 8)).pack(side="left")
            tk.Label(row, text=name, bg=C.PANEL, fg=C.TEXT,
                     font=(UI_FONT, 9)).pack(side="left", padx=(px(4), 0))
            pct_s = "%.0f%%" % (val * 100.0 / denom) if denom else "0%"
            tk.Label(row, text="%s tok · %s" % (self._fmt_speed(val), pct_s),
                     bg=C.PANEL, fg=C.MUTED,
                     font=(MONO_FONT, 8)).pack(side="right")
        if ctx_max and real_used:
            rem = max(0, ctx_max - used)
            tk.Label(inner, text="剩余可用约 %s token" % self._fmt_speed(rem),
                     bg=C.PANEL, fg=C.MUTED,
                     font=(UI_FONT, 8)).pack(anchor="w", pady=(px(8), 0))
        else:
            tk.Label(inner, text="（按字符估算，发送一次后以真实 token 校准）",
                     bg=C.PANEL, fg=C.MUTED,
                     font=(UI_FONT, 8)).pack(anchor="w", pady=(px(8), 0))
        win.update_idletasks()
        w = win.winfo_reqwidth()
        h = win.winfo_reqheight()
        try:
            rx = self.ctx_ring.winfo_rootx()
            ry = self.ctx_ring.winfo_rooty()
            sw = self.root.winfo_screenwidth()
            x = min(max(8, rx + px(28) - w), sw - w - 8)
            y = max(8, ry - h - px(8))
            win.geometry("%dx%d+%d+%d" % (w, h, x, y))
        except Exception:
            win.geometry("+%d+%d" % (self.root.winfo_rootx() + 200,
                                     self.root.winfo_rooty() + 200))
        self._ctx_pop = win
        win.bind("<Escape>", lambda e: self._close_ctx_popup())
        win.bind("<FocusOut>",
                 lambda e: self.root.after(120, self._maybe_close_ctx_popup))
        try:
            win.focus_force()
        except Exception:
            pass

    def _show_session_stats(self):
        t = self.totals
        tk = self.tk
        s = self.scale

        def px(v):
            return int(v * s)

        win = tk.Toplevel(self.root)
        win.title("本次会话统计")
        win.configure(bg=C.BG)
        win.transient(self.root)
        win.resizable(False, False)
        w, h = px(350), px(320)
        try:
            rx, ry = self.root.winfo_rootx(), self.root.winfo_rooty()
            rw, rh = self.root.winfo_width(), self.root.winfo_height()
            win.geometry("%dx%d+%d+%d" % (
                w, h, max(0, rx + (rw - w) // 2),
                max(0, ry + (rh - h) // 2)))
        except Exception:
            win.geometry("%dx%d" % (w, h))
        win.bind("<Escape>", lambda e: win.destroy())
        enable_dark_titlebar(win)
        win.after(150, lambda: enable_dark_titlebar(win))
        head = tk.Frame(win, bg=C.BG, padx=px(16), pady=px(12))
        head.pack(fill="x")
        tk.Label(head, text="会话统计", bg=C.BG, fg=C.TEXT,
                 font=(UI_FONT, 12, "bold")).pack(anchor="w")
        tk.Label(head, text="「%s」· 模型 %s" % (
            self.session_name, self.model_var.get()), bg=C.BG, fg=C.MUTED,
            font=(UI_FONT, 8)).pack(anchor="w", pady=(px(2), 0))
        card = tk.Frame(win, bg=C.PANEL, padx=px(16), pady=px(12),
                        highlightthickness=1, highlightbackground=C.BORDER)
        card.pack(fill="both", expand=True, padx=px(14), pady=(0, px(14)))
        avg_dec = (t["dec_sum"] / t["dec_n"]) if t.get("dec_n") else 0.0
        avg_pre = (t["pre_sum"] / t["pre_n"]) if t.get("pre_n") else 0.0
        ctx_max = getattr(self, "_ctx_max", 0) or 0
        rows = [
            ("对话步数（模型调用）", "%d 步" % int(t.get("turns", 0))),
            ("Token 合计", "%s tok" % self._fmt_speed(
                int(t.get("in", 0) + t.get("out", 0)))),
            ("输入 / 输出", "%s / %s" % (
                self._fmt_speed(int(t.get("in", 0))),
                self._fmt_speed(int(t.get("out", 0))))),
            ("平均生成速度", "%.2f t/s" % avg_dec if t.get("dec_n") else "-"),
            ("平均预填充速度",
             self._fmt_speed(avg_pre) if t.get("pre_n") else "-"),
            ("最近一轮", "%s tok · 输入 %s" % (
                self._fmt_speed(int(t.get("last_tok", 0))),
                self._fmt_speed(int(t.get("last_in", 0))))),
            ("上下文占用", "%s / %s" % (
                self._fmt_speed(int(getattr(self, "_ctx_used", 0) or 0)),
                self._fmt_ctx(ctx_max) if ctx_max else "-")),
        ]
        for k, v in rows:
            row = tk.Frame(card, bg=C.PANEL)
            row.pack(fill="x", pady=px(4))
            tk.Label(row, text=k, bg=C.PANEL, fg=C.MUTED,
                     font=(UI_FONT, 9)).pack(side="left")
            tk.Label(row, text=v, bg=C.PANEL, fg=C.TEXT,
                     font=(MONO_FONT, 9, "bold")).pack(side="right")

    # ---------------- 设置页（主窗口内页面切换，不是新窗口）

    def _card(self, parent, title, subtitle=""):
        tk = self.tk
        s = self.scale
        card = tk.Frame(parent, bg=C.PANEL, padx=int(16 * s), pady=int(14 * s),
                        highlightthickness=1, highlightbackground=C.BORDER,
                        highlightcolor=C.BORDER)
        tk.Label(card, text=title, bg=C.PANEL, fg=C.TEXT,
                 font=(UI_FONT, 11, "bold")).pack(anchor="w")
        if subtitle:
            tk.Label(card, text=subtitle, bg=C.PANEL, fg=C.MUTED,
                     font=(UI_FONT, 8), justify="left").pack(anchor="w",
                                                              pady=(int(3 * s), 0))
        body = tk.Frame(card, bg=C.PANEL)
        body.pack(fill="both", expand=True, pady=(int(10 * s), 0))
        return card, body

    def _build_settings_page(self):
        tk, ttk = self.tk, self.ttk
        s = self.scale

        def px(v):
            return int(v * s)

        page = tk.Frame(self.root, bg=C.BG, padx=px(22), pady=px(14))
        self.settings_page = page

        head = tk.Frame(page, bg=C.BG)
        head.pack(fill="x")
        ttk.Button(head, text="← 返回对话", style="Ghost.TButton",
                   command=self.hide_settings).pack(side="left")
        tk.Label(head, text="设置", bg=C.BG, fg=C.TEXT,
                 font=(UI_FONT, 15, "bold")).pack(side="left", padx=(px(14), 0))
        tk.Label(head, text="识别本机配置与软件 → 推荐模型 / 授权软件",
                 bg=C.BG, fg=C.MUTED, font=(UI_FONT, 9)).pack(side="left",
                                                             padx=px(12))
        ttk.Button(head, text="重新检测", style="Ghost.TButton",
                   command=self.refresh_hardware).pack(side="right")
        ttk.Button(head, text="清理缓存", style="Ghost.TButton",
                   command=self._on_clean_cache).pack(side="right",
                                                      padx=(0, px(8)))

        cols = tk.Frame(page, bg=C.BG)
        cols.pack(fill="both", expand=True, pady=(px(14), 0))
        cols.columnconfigure(0, weight=5, uniform="cfg")
        cols.columnconfigure(1, weight=5, uniform="cfg")
        cols.columnconfigure(2, weight=5, uniform="cfg")
        cols.rowconfigure(0, weight=3)
        cols.rowconfigure(1, weight=0)

        # --- 左：电脑配置
        card, body = self._card(cols, "电脑配置")
        card.grid(row=0, column=0, sticky="nsew", padx=(0, px(12)))

        self.hw_vars = {}
        spec = [("cpu", "处理器"), ("cores", "核心 / 线程"), ("ram", "内存"),
                ("gpu", "显卡"), ("vram", "显存"), ("disk", "磁盘"),
                ("os", "系统")]
        for key, label in spec:
            rowf = tk.Frame(body, bg=C.PANEL)
            rowf.pack(fill="x", pady=px(3))
            tk.Label(rowf, text=label, width=8, anchor="w", bg=C.PANEL,
                     fg=C.MUTED, font=(UI_FONT, 9)).pack(side="left")
            var = tk.StringVar(value="-")
            self.hw_vars[key] = var
            tk.Label(rowf, textvariable=var, bg=C.PANEL, fg=C.TEXT,
                     font=(UI_FONT, 9), anchor="w", justify="left",
                     wraplength=px(300)).pack(side="left", fill="x",
                                              expand=True)

        self.hw_status_var = tk.StringVar(value="")
        tk.Label(body, textvariable=self.hw_status_var, bg=C.PANEL,
                 fg=C.MUTED, font=(UI_FONT, 8)).pack(anchor="w",
                                                     pady=(px(6), 0))

        tk.Frame(body, bg=C.BORDER, height=1).pack(fill="x", pady=(px(12), px(8)))
        tk.Label(body, text="选模型建议", bg=C.PANEL, fg=C.TEXT,
                 font=(UI_FONT, 9, "bold")).pack(anchor="w")
        self.hw_tip_var = tk.StringVar(
            value="检测完配置后，这里会给出这台机器适合的模型档位。")
        tk.Label(body, textvariable=self.hw_tip_var, bg=C.PANEL, fg=C.MUTED,
                 font=(UI_FONT, 9), anchor="w", justify="left",
                 wraplength=px(300)).pack(anchor="w", pady=(px(4), 0))

        # --- 右：模型推荐
        card2, body2 = self._card(
            cols, "适合本机的模型",
            "按显存留 15% 余量估算；点「安装」自动装好 Ollama 并下载模型")
        card2.grid(row=0, column=1, sticky="nsew", padx=(0, px(12)))
        self._install_busy = False
        self._install_model = ""
        self._install_pct = 0.0
        self._install_text = ""
        self.rec_action = tk.Frame(body2, bg=C.PANEL)
        self.rec_action.pack(fill="x", pady=(0, px(8)))
        self.rec_install_btn = PillButton(
            self.rec_action, text="一键安装 Ollama + 推荐模型",
            command=self._on_one_click_install, kind="primary",
            height=px(34), padx=px(16), bg=C.PANEL,
            font=(UI_FONT, 9, "bold"))
        self.rec_install_btn.pack(fill="x")
        self.rec_prog_wrap = tk.Frame(body2, bg=C.PANEL)
        self.rec_prog_canvas = tk.Canvas(
            self.rec_prog_wrap, height=px(6), bg=C.TRACK,
            highlightthickness=0, bd=0)
        self.rec_prog_canvas.pack(fill="x")
        self.rec_prog_fill = self.rec_prog_canvas.create_rectangle(
            0, 0, 0, px(6), fill=C.ACCENT, outline="")
        self.rec_prog_canvas.bind(
            "<Configure>", lambda e=None: self._draw_install_progress())
        self.rec_box = tk.Frame(body2, bg=C.PANEL)
        self.rec_box.pack(fill="both", expand=True)
        self.rec_status_var = tk.StringVar(value="")
        tk.Label(body2, textvariable=self.rec_status_var, bg=C.PANEL,
                 fg=C.MUTED, font=(UI_FONT, 8), justify="left",
                 wraplength=px(330)).pack(anchor="w", pady=(px(6), 0))

        # --- 右二：本地软件调用（自动识别 + 允许清单）
        card_apps, body_apps = self._card(
            cols, "本地软件调用",
            "自动识别本机可调用的程序；只有勾选的才允许 AI 直接启动")
        card_apps.grid(row=0, column=2, sticky="nsew")

        self.app_allow_var = tk.BooleanVar(value=self.allow_local_apps)
        FlatCheck(body_apps,
                  text="允许 AI 启动下面勾选的软件（总开关）",
                  variable=self.app_allow_var,
                  command=self._save_apps).pack(anchor="w")
        self.apps_state_var = tk.StringVar(value="正在扫描本机软件…")
        tk.Label(body_apps, textvariable=self.apps_state_var, bg=C.PANEL,
                 fg=C.MUTED, font=(UI_FONT, 8), justify="left",
                 wraplength=px(330)).pack(anchor="w", pady=(px(3), px(6)))

        bar = tk.Frame(body_apps, bg=C.PANEL)
        bar.pack(fill="x", pady=(0, px(5)))
        tk.Label(bar, text="搜索", bg=C.PANEL, fg=C.MUTED,
                 font=(UI_FONT, 9)).pack(side="left")
        self.app_search_var = tk.StringVar()
        tk.Entry(bar, textvariable=self.app_search_var, bg=C.PANEL2, fg=C.TEXT,
                 insertbackground=C.TEXT, relief="flat", highlightthickness=1,
                 highlightbackground=C.BORDER, highlightcolor=C.ACCENT,
                 font=(UI_FONT, 9)).pack(side="left", fill="x", expand=True,
                                        padx=(px(6), px(6)), ipady=px(3))
        self.app_search_var.trace_add(
            "write", lambda *a: self._render_app_rows())
        ttk.Button(bar, text="重新扫描", style="Ghost.TButton",
                   command=self.refresh_local_apps).pack(side="right")

        wrap = tk.Frame(body_apps, bg=C.PANEL)
        wrap.pack(fill="both", expand=True)
        self.app_canvas = tk.Canvas(wrap, bg=C.PANEL, highlightthickness=0, bd=0)
        vsb = ttk.Scrollbar(wrap, orient="vertical", command=self.app_canvas.yview)
        self.app_canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self.app_canvas.pack(side="left", fill="both", expand=True)
        self.app_rows_box = tk.Frame(self.app_canvas, bg=C.PANEL)
        self._app_win = self.app_canvas.create_window(
            (0, 0), window=self.app_rows_box, anchor="nw")
        self.app_rows_box.bind(
            "<Configure>",
            lambda e: self.app_canvas.configure(
                scrollregion=self.app_canvas.bbox("all")))
        self.app_canvas.bind(
            "<Configure>",
            lambda e: self.app_canvas.itemconfigure(self._app_win, width=e.width))
        self.app_canvas.bind(
            "<Enter>",
            lambda e: self.app_canvas.bind_all("<MouseWheel>", self._on_apps_wheel))
        self.app_canvas.bind(
            "<Leave>", lambda e: self.app_canvas.unbind_all("<MouseWheel>"))

        tk.Label(body_apps,
                 text="总开关关闭、或软件没勾选时，AI 的启动请求会被直接拒绝；"
                      "新装了软件点「重新扫描」。",
                 bg=C.PANEL, fg=C.MUTED, font=(UI_FONT, 8), justify="left",
                 wraplength=px(330)).pack(anchor="w", pady=(px(6), 0))

        # --- 底部：偏好
        card4, body4 = self._card(cols, "偏好设置")
        card4.grid(row=1, column=0, columnspan=3, sticky="nsew",
                   pady=(px(12), 0))

        opts = tk.Frame(body4, bg=C.PANEL)
        opts.pack(fill="x")

        lang_row = tk.Frame(body4, bg=C.PANEL)
        lang_row.pack(fill="x", pady=(0, px(9)))
        tk.Label(lang_row, text="界面语言", bg=C.PANEL, fg=C.TEXT,
                 font=(UI_FONT, 9, "bold")).pack(side="left")
        for _code, _name in (("zh", "简体中文"), ("en", "English")):
            _active = (UI_LANG == _code)
            PillButton(lang_row, text=_name,
                       command=lambda c=_code: self._set_ui_language(c),
                       kind="primary" if _active else "secondary",
                       height=px(30), padx=px(14), bg=C.PANEL,
                       font=(UI_FONT, 9, "bold" if _active else "normal")
                       ).pack(side="left", padx=(px(10), 0))
        tk.Label(lang_row, text="Switch interface language; saved automatically.",
                 bg=C.PANEL, fg=C.MUTED,
                 font=(UI_FONT, 8)).pack(side="left", padx=(px(12), 0))
        self.auto_ollama_var = tk.BooleanVar(value=self.auto_ollama)
        FlatCheck(opts, text="启动时自动启动 Ollama",
                  variable=self.auto_ollama_var,
                  command=self._save_prefs).pack(side="left")
        self.show_think_var = tk.BooleanVar(value=self.show_think)
        FlatCheck(opts, text="显示思考过程与用时",
                  variable=self.show_think_var,
                  command=self._save_prefs).pack(side="left", padx=(px(22), 0))
        self.auto_sum_var = tk.BooleanVar(value=self.auto_summary_enabled)
        FlatCheck(opts, text="自动总结上下文记忆",
                  variable=self.auto_sum_var,
                  command=self._save_prefs).pack(side="left", padx=(px(22), 0))
        self.close_ollama_var = tk.BooleanVar(value=self.close_ollama)
        FlatCheck(opts, text="关闭软件时退出 Ollama",
                  variable=self.close_ollama_var,
                  command=self._save_prefs).pack(side="left", padx=(px(22), 0))

        tk.Frame(body4, bg=C.BORDER, height=1).pack(fill="x", pady=(px(7), px(6)))

        dirs = tk.Frame(body4, bg=C.PANEL)
        dirs.pack(fill="x")
        dirs.columnconfigure(0, weight=1, uniform="d")
        dirs.columnconfigure(1, weight=1, uniform="d")

        self.out_dir_var = tk.StringVar(value=str(OUTPUT_DIR or ""))
        self._dir_row(dirs, 0, "生成产物保存地址", self.out_dir_var,
                      self._choose_output_dir, self._open_output_dir,
                      self._reset_output_dir)
        self.chatlog_var = tk.StringVar(value=str(CHATLOG_DIR or ""))
        self._dir_row(dirs, 1, "对话记录保存地址", self.chatlog_var,
                      self._choose_chatlog_dir, self._open_chatlog_dir,
                      self._reset_chatlog_dir)

        self.out_dir_tip = tk.StringVar()
        self._refresh_output_tip()
        self.chatlog_tip = tk.StringVar()
        self._refresh_chatlog_tip()
        tk.Label(dirs, textvariable=self.out_dir_tip, bg=C.PANEL, fg=C.MUTED,
                 font=(UI_FONT, 8), justify="left", wraplength=px(780)).grid(
            row=1, column=0, sticky="w", padx=(0, px(14)), pady=(px(3), 0))
        tk.Label(dirs, textvariable=self.chatlog_tip, bg=C.PANEL, fg=C.MUTED,
                 font=(UI_FONT, 8), justify="left", wraplength=px(780)).grid(
            row=1, column=1, sticky="w", pady=(px(3), 0))

    def _ask_clean_cache(self, info):
        """设置页「清理缓存」确认弹窗，列出明细并确认后再删。"""
        tk = self.tk
        px = lambda v: int(v * self.scale)  # noqa: E731
        win = tk.Toplevel(self.root)
        win.title("清理缓存")
        win.configure(bg=C.PANEL)
        win.resizable(False, False)
        win.transient(self.root)
        win.attributes("-topmost", True)

        box = tk.Frame(win, bg=C.PANEL, padx=px(24), pady=px(20))
        box.pack(fill="both", expand=True)
        tk.Label(box, text="清理本机缓存", bg=C.PANEL, fg=C.TEXT,
                 font=(UI_FONT, 14, "bold")).pack(anchor="w")
        tk.Label(box, text="将清理以下缓存，预计释放 %s："
                 % self._fmt_size(info.get("total_bytes", 0)),
                 bg=C.PANEL, fg=C.MUTED, font=(UI_FONT, 10)).pack(
            anchor="w", pady=(px(6), px(10)))

        rows = tk.Frame(box, bg=C.PANEL2, padx=px(12), pady=px(10),
                        highlightthickness=1, highlightbackground=C.BORDER)
        rows.pack(fill="x")
        for label, count, size in (
                ("临时文件残留", len(info.get("mei") or []),
                 info.get("mei_bytes", 0)),
                ("AI 截图缓存", len(info.get("shots") or []),
                 info.get("shot_bytes", 0))):
            rowf = tk.Frame(rows, bg=C.PANEL2)
            rowf.pack(fill="x", pady=px(2))
            tk.Label(rowf, text=label, width=13, anchor="w", bg=C.PANEL2,
                     fg=C.TEXT, font=(UI_FONT, 9)).pack(side="left")
            tk.Label(rowf, text="%d 项" % count, width=6, anchor="w",
                     bg=C.PANEL2, fg=C.MUTED, font=(UI_FONT, 9)).pack(
                side="left")
            tk.Label(rowf, text=self._fmt_size(size), anchor="e", bg=C.PANEL2,
                     fg=C.TEXT, font=(UI_FONT, 9)).pack(side="right")

        tk.Label(box,
                 text="不会删除：会话、记忆、知识库、修改备份、对话记录，"
                      "以及已生成的文档和代码项目。",
                 bg=C.PANEL, fg=C.MUTED, font=(UI_FONT, 9), justify="left",
                 wraplength=px(420)).pack(anchor="w", pady=(px(10), px(14)))

        row = tk.Frame(box, bg=C.PANEL)
        row.pack(fill="x")
        result = {"ok": False}

        def do_clean():
            result["ok"] = True
            win.destroy()

        PillButton(row, text="清理 %s" % self._fmt_size(
            info.get("total_bytes", 0)), command=do_clean, kind="primary",
            height=36, padx=22, bg=C.PANEL,
            font=(UI_FONT, 9, "bold")).pack(side="right")
        PillButton(row, text="取 消", command=win.destroy, kind="pearl",
                   height=36, padx=22, bg=C.PANEL,
                   font=(UI_FONT, 9)).pack(side="right", padx=(0, px(8)))

        win.update_idletasks()
        try:
            x = self.root.winfo_rootx() + (
                self.root.winfo_width() - win.winfo_width()) // 2
            y = self.root.winfo_rooty() + (
                self.root.winfo_height() - win.winfo_height()) // 3
            win.geometry("+%d+%d" % (max(0, x), max(0, y)))
        except Exception:
            pass
        win.grab_set()
        win.focus_force()
        enable_dark_titlebar(win)
        win.wait_window()
        return result["ok"]

    def _on_clean_cache(self):
        from tkinter import messagebox
        info = scan_cache()
        if not info.get("mei") and not info.get("shots"):
            messagebox.showinfo(
                "清理缓存",
                "当前没有可清理的缓存。\n\n会话、记忆、知识库、修改备份和生成的文件不会动。",
                parent=self.root)
            return
        if not self._ask_clean_cache(info):
            return
        res = clean_cache(info)
        freed = self._fmt_size(res["freed_bytes"])
        if res["failed"]:
            names = "、".join(res["failed"][:3])
            if len(res["failed"]) > 3:
                names += " 等"
            msg = ("已清理 %d 项，释放 %s；%d 项正在被占用已跳过（%s）。"
                   % (res["removed"], freed, len(res["failed"]), names))
        else:
            msg = ("已清理 %d 项缓存，释放 %s。\n"
                   "会话、记忆、知识库、修改备份和任务产物均未改动。"
                   % (res["removed"], freed))
        self.status_var.set("已清理缓存 %s" % freed)
        messagebox.showinfo("清理缓存", msg, parent=self.root)

    def _dir_row(self, parent, col, label, var, pick, open_fn, reset):
        """偏好设置里一行「标签 + 路径输入框 + 选择/打开/恢复」。"""
        tk, ttk = self.tk, self.ttk
        px = lambda v: int(v * self.scale)  # noqa: E731
        row = tk.Frame(parent, bg=C.PANEL)
        row.grid(row=0, column=col, sticky="ew",
                 padx=(0, px(14)) if col == 0 else 0)
        tk.Label(row, text=label, bg=C.PANEL, fg=C.TEXT,
                 font=(UI_FONT, 9)).pack(side="left")
        ent = tk.Entry(row, textvariable=var, bg=C.PANEL2, fg=C.TEXT,
                       insertbackground=C.TEXT, relief="flat",
                       highlightthickness=1, highlightbackground=C.BORDER,
                       highlightcolor=C.ACCENT, font=(UI_FONT, 9))
        ent.pack(side="left", fill="x", expand=True,
                 padx=(px(8), px(6)), ipady=px(3))
        ent.bind("<Return>", lambda e: self._save_prefs())
        ent.bind("<FocusOut>", lambda e: self._save_prefs())
        ttk.Button(row, text="选择", style="Ghost.TButton",
                   command=pick).pack(side="left")
        ttk.Button(row, text="打开", style="Ghost.TButton",
                   command=open_fn).pack(side="left", padx=(px(5), 0))
        ttk.Button(row, text="默认", style="Ghost.TButton",
                   command=reset).pack(side="left", padx=(px(5), 0))
        return row

    def toggle_settings(self):
        if self.settings_visible:
            self.hide_settings()
        else:
            self.show_settings()

    def show_settings(self):
        if self.settings_visible:
            return
        if getattr(self, "kb_visible", False):
            self.hide_kb()
        self.settings_visible = True
        self.proj_bar.pack_forget()
        self.proj_line.pack_forget()
        self.body.pack_forget()
        self.settings_page.pack(fill="both", expand=True,
                                before=self.status_bar)
        self.status_var.set("设置")
        self.refresh_hardware()
        if not self.apps_scanned:
            self.refresh_local_apps()
        else:
            self._update_apps_state()

    def hide_settings(self):
        if not self.settings_visible:
            return
        self.settings_visible = False
        self.settings_page.pack_forget()
        self.proj_bar.pack(fill="x", before=self.status_bar)
        self.proj_line.pack(fill="x", before=self.status_bar)
        self.body.pack(fill="both", expand=True, before=self.status_bar)
        self.status_var.set("就绪")

    def _kb_toggle_enabled(self):
        global KB_ENABLED
        KB_ENABLED = bool(self.kb_on_var.get())
        try:
            cfg = load_config()
            cfg["kb_enabled"] = KB_ENABLED
            save_config(cfg)
        except Exception:
            pass
        self.kb_status_var.set("回答时会参考知识库" if KB_ENABLED
                               else "已关闭：回答不再检索知识库")

    def _kb_stats_text(self):
        st = kb_stats()
        if not st["files"]:
            return "还没有资料。点右上「添加文件」或「添加文件夹」。"
        size = ("%.0f KB" % (st["size"] * 1024)) if st["size"] < 1 \
            else ("%.1f MB" % st["size"])
        return ("%d 个文件 · %d 个片段 · %s检索 · 索引 %s"
                % (st["files"], st["chunks"], st["mode"], size))

    def _kb_refresh(self):
        if getattr(self, "kb_stats_var", None):
            self.kb_stats_var.set(self._kb_stats_text())
        self._render_kb_rows()

    def _render_kb_rows(self):
        box = getattr(self, "kb_rows_box", None)
        if box is None:
            return
        for w in box.winfo_children():
            w.destroy()
        idx = kb_load()
        files = idx.get("files") or []
        if not files:
            tk.Label(box, text="知识库是空的。\n加进来的文档会切片、建索引，"
                              "回答时自动挑最相关的几段给模型。",
                     bg=C.PANEL, fg=C.MUTED, font=(UI_FONT, 9),
                     justify="left").pack(anchor="w", pady=(4, 0))
            return
        s = self.scale
        for f in sorted(files, key=lambda x: x.get("name", "")):
            row = tk.Frame(box, bg=C.PANEL)
            row.pack(fill="x", pady=(int(4 * s), 0))
            left = tk.Frame(row, bg=C.PANEL)
            left.pack(side="left", fill="x", expand=True)
            name = f.get("name", "?")
            if len(name) > 46:
                name = name[:44] + "…"
            tk.Label(left, text=name, bg=C.PANEL, fg=C.TEXT,
                     font=(UI_FONT, 9), anchor="w").pack(anchor="w")
            meta = "%d 片段 · %s · %s" % (
                int(f.get("chunks") or 0),
                "向量" if f.get("vec") else "关键词",
                "%.1f KB" % (int(f.get("size") or 0) / 1024.0))
            tk.Label(left, text=meta, bg=C.PANEL, fg=C.MUTED,
                     font=(UI_FONT, 8), anchor="w").pack(anchor="w")
            tk.Button(row, text="删除", bg=C.PANEL, fg=C.RED, bd=0,
                      relief="flat", activebackground=C.PANEL2,
                      activeforeground=C.RED, font=(UI_FONT, 8),
                      cursor="hand2",
                      command=lambda p=f.get("path"): self._kb_remove(p)
                      ).pack(side="right")
            tk.Frame(box, bg=C.BORDER, height=1).pack(fill="x",
                                                      pady=(int(4 * s), 0))

    def _kb_remove(self, path):
        idx = kb_load()
        idx["chunks"] = [c for c in idx["chunks"] if c.get("p") != path]
        idx["files"] = [f for f in idx["files"] if f.get("path") != path]
        kb_save()
        self._kb_refresh()
        self.kb_status_var.set("已移除：%s" % os.path.basename(path or ""))

    def _kb_open_dir(self):
        d = kb_root()
        try:
            os.startfile(d)
            self.kb_status_var.set("已打开：%s" % d)
        except Exception as exc:
            self.kb_status_var.set("打开失败：%s" % exc)

    def _kb_add_files(self):
        from tkinter import filedialog
        paths = filedialog.askopenfilenames(
            title="选择要加入知识库的文件",
            filetypes=[("支持的文档", "*.txt *.md *.docx *.pdf *.csv *.json "
                                   "*.py *.c *.h *.cpp *.js *.html"),
                       ("所有文件", "*.*")])
        if paths:
            self._kb_add_async(list(paths))

    def _kb_add_folder(self):
        from tkinter import filedialog
        d = filedialog.askdirectory(title="选择文件夹（会递归加入支持的文档）")
        if d:
            self._kb_add_async([d])

    def _kb_add_async(self, paths):
        files = kb_collect(paths)
        if not files:
            self.kb_status_var.set("这些路径里没有支持的文件"
                                   "（txt / md / docx / pdf / 代码）")
            return
        self.kb_status_var.set("准备索引 %d 个文件…" % len(files))

        def work():
            model = kb_embed_model_name()
            ok, errs = 0, []
            for i, p in enumerate(files, 1):
                self.post(self.kb_status_var.set,
                          "正在索引 %d/%d：%s" % (i, len(files),
                                                os.path.basename(p)))
                try:
                    _n, err = kb_add_file(p, model)
                except Exception as exc:
                    err = str(exc)
                if err:
                    errs.append("%s：%s" % (os.path.basename(p), err))
                else:
                    ok += 1
            self.post(self._kb_after_add, ok, errs, len(files))

        threading.Thread(target=work, daemon=True).start()

    def _kb_after_add(self, ok, errs, total):
        self._kb_refresh()
        msg = "完成：%d/%d 个文件已入库" % (ok, total)
        if errs:
            msg += "；失败 %d 个（%s）" % (len(errs), errs[0])
        self.kb_status_var.set(msg)

    def _kb_reindex(self):
        idx = kb_load()
        paths = [f.get("path") for f in (idx.get("files") or [])
                 if f.get("path") and os.path.isfile(f.get("path"))]
        if not paths:
            self.kb_status_var.set("没有可重建的文件")
            return
        self._kb_add_async(paths)

    def toggle_kb(self):
        if self.kb_visible:
            self.hide_kb()
        else:
            self.show_kb()

    def show_kb(self):
        if self.kb_visible:
            return
        if self.settings_visible:
            self.hide_settings()
        self.kb_visible = True
        self.proj_bar.pack_forget()
        self.proj_line.pack_forget()
        self.body.pack_forget()
        self.kb_page.pack(fill="both", expand=True, before=self.status_bar)
        self.status_var.set("知识库")
        self._kb_refresh()

    def hide_kb(self):
        if not self.kb_visible:
            return
        self.kb_visible = False
        self.kb_page.pack_forget()
        self.proj_bar.pack(fill="x", before=self.status_bar)
        self.proj_line.pack(fill="x", before=self.status_bar)
        self.body.pack(fill="both", expand=True, before=self.status_bar)
        self.status_var.set("就绪")

    def _build_kb_page(self):
        tk, ttk = self.tk, self.ttk
        s = self.scale

        def px(v):
            return int(v * s)

        page = tk.Frame(self.root, bg=C.BG, padx=px(22), pady=px(14))
        self.kb_page = page

        head = tk.Frame(page, bg=C.BG)
        head.pack(fill="x")
        ttk.Button(head, text="← 返回对话", style="Ghost.TButton",
                   command=self.hide_kb).pack(side="left")
        tk.Label(head, text="知识库", bg=C.BG, fg=C.TEXT,
                 font=(UI_FONT, 15, "bold")).pack(side="left", padx=(px(14), 0))
        tk.Label(head, text="加资料 → 自动切片建索引 → 回答时引用并注明出处",
                 bg=C.BG, fg=C.MUTED, font=(UI_FONT, 9)).pack(side="left",
                                                             padx=px(12))
        PillButton(head, text="添加文件", command=self._kb_add_files,
                   kind="primary", height=px(36), padx=px(18), bg=C.BG,
                   font=(UI_FONT, 9, "bold")).pack(side="right")
        PillButton(head, text="添加文件夹", command=self._kb_add_folder,
                   kind="secondary", height=px(36), padx=px(16), bg=C.BG,
                   font=(UI_FONT, 9)).pack(side="right", padx=(0, px(8)))
        ttk.Button(head, text="重建索引", style="Ghost.TButton",
                   command=self._kb_reindex).pack(side="right",
                                                   padx=(0, px(8)))

        cols = tk.Frame(page, bg=C.BG)
        cols.pack(fill="both", expand=True, pady=(px(14), 0))
        cols.columnconfigure(0, weight=7, uniform="kb")
        cols.columnconfigure(1, weight=4, uniform="kb")
        cols.rowconfigure(0, weight=1)

        card, body = self._card(cols, "已加入的文档")
        card.grid(row=0, column=0, sticky="nsew", padx=(0, px(12)))

        self.kb_stats_var = tk.StringVar(value=self._kb_stats_text())
        tk.Label(body, textvariable=self.kb_stats_var, bg=C.PANEL, fg=C.MUTED,
                 font=(UI_FONT, 8), anchor="w").pack(anchor="w",
                                                     pady=(0, px(6)))

        wrap = tk.Frame(body, bg=C.PANEL)
        wrap.pack(fill="both", expand=True)
        self.kb_canvas = tk.Canvas(wrap, bg=C.PANEL, highlightthickness=0, bd=0)
        vsb = ttk.Scrollbar(wrap, orient="vertical",
                            command=self.kb_canvas.yview)
        self.kb_canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self.kb_canvas.pack(side="left", fill="both", expand=True)
        self.kb_rows_box = tk.Frame(self.kb_canvas, bg=C.PANEL)
        self._kb_win = self.kb_canvas.create_window(
            (0, 0), window=self.kb_rows_box, anchor="nw")
        self.kb_rows_box.bind(
            "<Configure>",
            lambda e: self.kb_canvas.configure(
                scrollregion=self.kb_canvas.bbox("all")))
        self.kb_canvas.bind(
            "<Configure>",
            lambda e: self.kb_canvas.itemconfigure(self._kb_win, width=e.width))
        self.kb_canvas.bind(
            "<Enter>", lambda e: self.kb_canvas.bind_all(
                "<MouseWheel>",
                lambda ev: self.kb_canvas.yview_scroll(
                    int(-ev.delta / 120), "units")))
        self.kb_canvas.bind(
            "<Leave>", lambda e: self.kb_canvas.unbind_all("<MouseWheel>"))

        self.kb_status_var = tk.StringVar(
            value="支持 txt / md / docx / pdf / csv / json 和常见代码文件")
        tk.Label(body, textvariable=self.kb_status_var, bg=C.PANEL, fg=C.MUTED,
                 font=(UI_FONT, 8), justify="left",
                 wraplength=px(520)).pack(anchor="w", pady=(px(8), 0))

        card2, body2 = self._card(cols, "怎么用",
                                  "资料只存在本机；检索不到就不硬编")
        card2.grid(row=0, column=1, sticky="nsew")
        tips = [
            "1. 右上「添加文件」选 docx / pdf / txt / md，或「添加文件夹」整批加",
            "2. 装了 nomic-embed-text 就自动建向量索引（语义检索）；没有就用关键词匹配",
            "3. 提问时程序取最相关的 %d 段（最多 %d 字）拼进提示词，"
            "并在回答里标（文件名）" % (KB_TOP_K, KB_MAX_CHARS),
            "4. 大文件第一次索引要等十几秒到几分钟，状态栏会显示进度",
            "5. 换了资料或改了文件，点「重建索引」；删文件直接点行尾「删除」",
        ]
        for t in tips:
            tk.Label(body2, text=t, bg=C.PANEL, fg=C.MUTED, font=(UI_FONT, 9),
                     justify="left", anchor="w", wraplength=px(430)).pack(
                anchor="w", pady=(0, px(7)), fill="x")

        tk.Frame(body2, bg=C.BORDER, height=1).pack(fill="x",
                                                    pady=(px(4), px(8)))
        self.kb_on_var = tk.BooleanVar(value=KB_ENABLED)
        FlatCheck(body2, text="回答问题时参考知识库",
                  variable=self.kb_on_var,
                  command=self._kb_toggle_enabled).pack(anchor="w")
        ttk.Button(body2, text="打开知识库目录", style="Ghost.TButton",
                   command=self._kb_open_dir).pack(anchor="w",
                                                   pady=(px(10), 0))
        tk.Label(body2, text="目录：%s" % kb_root(), bg=C.PANEL, fg=C.MUTED,
                 font=(UI_FONT, 7), justify="left",
                 wraplength=px(300)).pack(anchor="w", pady=(px(6), 0))

    def _set_ui_language(self, lang):
        """切换界面语言：保存配置并原地重建界面，不关闭 Ollama。"""
        global UI_LANG
        lang = "en" if str(lang).lower().startswith("en") else "zh"
        if lang == UI_LANG:
            return
        try:
            self._capture_draft()
            self._save_session()
        except Exception:
            pass
        try:
            cfg = load_config()
            cfg["language"] = lang
            cfg["window_geom"] = self.root.geometry()
            cfg["window_zoomed"] = (self.root.state() == "zoomed")
            save_config(cfg)
        except Exception:
            pass
        try:
            self.stop_generation()
        except Exception:
            pass
        self.monitor_stop = True
        self._relaunch = True
        UI_LANG = lang
        try:
            for _aid in self.root.tk.call("after", "info"):
                self.root.after_cancel(_aid)
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass

    def _save_prefs(self):
        self.auto_ollama = bool(self.auto_ollama_var.get())
        self.show_think = bool(self.show_think_var.get())
        self.auto_summary_enabled = bool(self.auto_sum_var.get())
        _cvar = getattr(self, "close_ollama_var", None)
        self.close_ollama = bool(_cvar.get()) if _cvar is not None else True

        def norm(var, cur, label):
            if var is None:
                return cur
            raw = str(var.get() or "").strip().strip('"').strip()
            if not raw:
                return ""
            raw = os.path.normpath(os.path.expandvars(raw))
            try:
                os.makedirs(raw, exist_ok=True)
                return raw
            except Exception as exc:
                var.set(cur)
                self.status_var.set("%s不可用：%s" % (label, exc))
                return cur

        global OUTPUT_DIR, CHATLOG_DIR, NUM_CTX_PREF
        OUTPUT_DIR = norm(getattr(self, "out_dir_var", None), OUTPUT_DIR, "产物目录")
        CHATLOG_DIR = norm(getattr(self, "chatlog_var", None), CHATLOG_DIR,
                           "记录目录")

        cfg = load_config()
        cfg.update({"auto_start_ollama": self.auto_ollama,
                    "close_ollama": self.close_ollama,
                    "show_think": self.show_think,
                    "auto_summary": self.auto_summary_enabled,
                    "output_dir": OUTPUT_DIR,
                    "chatlog_dir": CHATLOG_DIR,
                    "num_ctx": NUM_CTX_PREF})
        save_config(cfg)
        for fn in (self._refresh_output_tip, self._refresh_chatlog_tip):
            try:
                fn()
            except Exception:
                pass
        try:
            self._refresh_ctx(self.model_var.get())
        except Exception:
            pass
        self.status_var.set("设置已保存")

    def _refresh_output_tip(self):
        tip = getattr(self, "out_dir_tip", None)
        if tip is None:
            return
        if OUTPUT_DIR:
            tip.set("新建文档直接存这里；AI 建的项目放它的 projects 子目录。")
        else:
            tip.set("留空＝默认：文档存当前项目目录（没有就桌面），项目存 D:\\mycode。")

    def _chatlog_root(self):
        d = str(CHATLOG_DIR or "").strip()
        if not d:
            d = os.path.join(BASE_DIR, "chats")
        try:
            os.makedirs(d, exist_ok=True)
            return d
        except Exception:
            return ""

    def _refresh_chatlog_tip(self):
        tip = getattr(self, "chatlog_tip", None)
        if tip is None:
            return
        d = self._chatlog_root()
        if CHATLOG_DIR:
            tip.set("每轮对话自动追加到这里的 .md 文件，可直接编辑或删除。")
        else:
            tip.set("留空＝默认存 %s（一个对话项目一个 .md，可手动删除）。" % d)

    def _choose_output_dir(self):
        from tkinter import filedialog

        init = str(OUTPUT_DIR or os.path.expanduser("~"))
        path = filedialog.askdirectory(title="选择生成产物保存地址",
                                       initialdir=init)
        if not path:
            return
        self.out_dir_var.set(os.path.normpath(path))
        self._save_prefs()

    def _open_output_dir(self):
        d = _output_root()
        if not d:
            self.status_var.set("还没设置产物目录，先点「选择」")
            return
        try:
            os.startfile(d)
            self.status_var.set("已打开：%s" % d)
        except Exception as exc:
            self.status_var.set("打开失败：%s" % exc)

    def _reset_output_dir(self):
        self.out_dir_var.set("")
        self._save_prefs()

    def _choose_chatlog_dir(self):
        from tkinter import filedialog

        init = str(CHATLOG_DIR or self._chatlog_root()
                   or os.path.expanduser("~"))
        path = filedialog.askdirectory(title="选择对话记录保存地址",
                                       initialdir=init)
        if not path:
            return
        self.chatlog_var.set(os.path.normpath(path))
        self._save_prefs()

    def _open_chatlog_dir(self):
        d = self._chatlog_root()
        if not d:
            self.status_var.set("记录目录不可用")
            return
        try:
            os.startfile(d)
            self.status_var.set("已打开：%s" % d)
        except Exception as exc:
            self.status_var.set("打开失败：%s" % exc)

    def _reset_chatlog_dir(self):
        self.chatlog_var.set("")
        self._save_prefs()

    def refresh_hardware(self):
        if not self.settings_page:
            return
        self.hw_status_var.set("正在读取 CPU / 显卡信息…")

        def work():
            self.post(self._apply_hardware, detect_hardware())

        threading.Thread(target=work, daemon=True).start()

    def _apply_hardware(self, hw):
        self.hw = hw
        v = self.hw_vars
        v["cpu"].set(hw.get("cpu") or "-")
        v["cores"].set("%d 核 / %d 线程" % (hw.get("cores") or 0,
                                          hw.get("threads") or 0))
        v["ram"].set("%.1f GB" % (hw.get("ram") or 0))
        v["gpu"].set(hw.get("gpu") or "未检测到 NVIDIA 独立显卡")
        if hw.get("vram"):
            v["vram"].set("%.1f GB · 驱动 %s" % (hw["vram"],
                                               hw.get("driver") or "-"))
        else:
            v["vram"].set("—")
        root = hw.get("disk_root") or ""
        v["disk"].set("%s %.0f GB 可用 / %.0f GB 总容量" % (
            root, hw.get("disk_free") or 0, hw.get("disk_total") or 0))
        v["os"].set(hw.get("os") or "-")
        self.hw_status_var.set("检测完成 · %s" % datetime.now().strftime("%H:%M:%S"))
        vram = float(hw.get("vram") or 0)
        if vram >= 11:
            tip = ("%.0f GB 显存：14B 量化模型也能跑，长上下文更稳；"
                   "同时开多个模型会互相抢显存。" % vram)
        elif vram >= 7:
            tip = ("%.0f GB 显存：7B / 9B 量化模型最稳（推荐 qwen2.5-coder:7b、"
                   "qwen3.5:9b）；14B 会溢出到内存，明显变慢。" % vram)
        elif vram >= 4:
            tip = ("%.0f GB 显存：建议 3B~7B 量化模型；上下文别开太大，"
                   "否则会挤占显存。" % vram)
        else:
            ram = float(hw.get("ram") or 0)
            tip = ("没检测到独立显卡（内存 %.0f GB）：建议 3B 以内的小模型，"
                   "或直接用云端模型。" % ram)
        self.hw_tip_var.set(tip)
        self._rebuild_recommendations()

    def _rebuild_recommendations(self):
        if not getattr(self, "rec_box", None):
            return
        tk, ttk = self.tk, self.ttk
        s = self.scale

        def px(v):
            return int(v * s)

        for w in self.rec_box.winfo_children():
            w.destroy()
        self.rec_row_btns = []
        hw = self.hw or {}
        vram = float(hw.get("vram") or 0)
        ram = float(hw.get("ram") or 0)
        budget = vram if vram > 0 else max(0.0, ram - 4.0)
        if not budget:
            self.rec_status_var.set("先点右上角「重新检测」读取配置")
            self._refresh_install_controls()
            return
        installed = set(getattr(self, "model_values", []) or [])
        current = self.model_var.get() or ""
        for name, size, note, tag in recommend_models(hw):
            row = tk.Frame(self.rec_box, bg=C.PANEL2, padx=px(10), pady=px(7))
            row.pack(fill="x", pady=px(3))
            if name in installed:
                ttk.Button(
                    row, text="使用", style="Ghost.TButton", width=4,
                    command=lambda n=name: self._use_model(n),
                    state=("disabled" if name == current else "normal")).pack(
                    side="right", padx=(px(8), 0))
            else:
                btn = ttk.Button(
                    row, text="安装", style="Ghost.TButton", width=4,
                    command=lambda n=name, sz=size: self._start_install_model(
                        n, sz))
                btn.pack(side="right", padx=(px(8), 0))
                if self._install_busy:
                    btn.state(["disabled"])
                self.rec_row_btns.append(btn)
            left = tk.Frame(row, bg=C.PANEL2)
            left.pack(side="left", fill="x", expand=True)
            top = tk.Frame(left, bg=C.PANEL2)
            top.pack(fill="x")
            tk.Label(top, text=name, bg=C.PANEL2, fg=C.TEXT,
                     font=(MONO_FONT, 10, "bold")).pack(side="left")
            tk.Label(top, text="  " + tr(tag), bg=C.PANEL2, fg=C.ACCENT,
                     font=(UI_FONT, 8)).pack(side="left")
            if name in installed:
                tk.Label(top, text="  已安装", bg=C.PANEL2, fg=C.GREEN,
                         font=(UI_FONT, 8)).pack(side="left")
            tk.Label(left, text="%.1f GB · %s" % (size, tr(note)), bg=C.PANEL2,
                     fg=C.MUTED, font=(UI_FONT, 8), anchor="w", justify="left",
                     wraplength=px(330)).pack(anchor="w", pady=(px(2), 0))

        if self._install_busy:
            self.rec_status_var.set(self._install_text or "正在安装模型…")
        else:
            self.rec_status_var.set(
                "按 %.1f GB %s 估算，一次只跑一个模型；点「安装」自动下载。"
                % (budget, "显存" if vram else "可用内存"))
        self._refresh_install_controls()

    def _recommended_target(self):
        """第一条还没安装的推荐模型，返回 (name, size)；都装了就返回空。"""
        installed = set(getattr(self, "model_values", []) or [])
        for name, size, _note, _tag in recommend_models(self.hw or {}):
            if name not in installed:
                return name, size
        return "", 0.0

    def _refresh_install_controls(self):
        btn = getattr(self, "rec_install_btn", None)
        if btn is None:
            return
        for b in getattr(self, "rec_row_btns", []) or []:
            try:
                if self._install_busy:
                    b.state(["disabled"])
                else:
                    b.state(["!disabled"])
            except Exception:
                pass
        if self._install_busy:
            btn.set_text("正在安装 %s…" % (self._install_model or "推荐模型"))
            btn.set_enabled(False)
            return
        target = self._recommended_target()
        if not target[0]:
            btn.set_text("推荐模型均已安装")
            btn.set_enabled(False)
            return
        app_exe, srv_exe = find_ollama_exes()
        connected = "已连接" in (self.ollama_var.get() or "")
        btn.set_enabled(True)
        if app_exe or srv_exe or connected:
            btn.set_text("下载推荐模型：%s" % target[0])
        else:
            btn.set_text("一键安装 Ollama + %s" % target[0])

    def _on_one_click_install(self):
        if self._install_busy:
            return
        name, size = self._recommended_target()
        if not name:
            self.rec_status_var.set("推荐模型都已经安装好了")
            return
        self._start_install_model(name, size)

    def _use_model(self, name):
        if name in (getattr(self, "model_values", None) or []):
            self._pick_model(name)
            self.rec_status_var.set("已切换到 %s" % name)
            self._rebuild_recommendations()
            self.rec_status_var.set("已切换到 %s" % name)

    def _draw_install_progress(self):
        cv = getattr(self, "rec_prog_canvas", None)
        if cv is None:
            return
        try:
            w = max(1, cv.winfo_width())
            h = max(2, int(6 * self.scale))
            pct = max(0.0, min(100.0, float(self._install_pct or 0)))
            cv.coords(self.rec_prog_fill, 0, 0, int(w * pct / 100.0), h)
        except Exception:
            pass

    def _set_install_progress(self, text, pct=None):
        self._install_text = str(text or "")
        try:
            self.rec_status_var.set(text)
        except Exception:
            pass
        if pct is not None:
            try:
                self._install_pct = max(0.0, min(100.0, float(pct)))
            except (TypeError, ValueError):
                pass
        self._draw_install_progress()
        try:
            self.status_var.set(text)
        except Exception:
            pass

    def _start_install_model(self, name, size=None):
        if getattr(self, "_install_busy", False):
            return
        if size is None:
            size = next((sz for n, sz, _n, _t in MODEL_CATALOG
                         if n == name), 0.0)
        from tkinter import messagebox
        need_ol = not any(find_ollama_exes()) and not ollama_alive(timeout=0.8)
        extra = ("本机还没安装 Ollama，会先下载官方安装包（约 2 GB）并静默安装。\n"
                 if need_ol else "")
        msg = ("%s将下载模型 %s（约 %.1f GB）。\n"
               "下载期间请保持网络畅通，可以继续使用软件。\n\n现在开始吗？"
               % (extra, name, size))
        if not messagebox.askyesno("一键安装模型", msg, parent=self.root):
            return
        self._install_busy = True
        self._install_model = name
        self._install_pct = 0.0
        try:
            px = lambda v: int(v * self.scale)  # noqa: E731
            self.rec_prog_wrap.pack(fill="x", pady=(px(2), px(8)),
                                    before=self.rec_box)
        except Exception:
            pass
        self._set_install_progress("准备安装 %s…" % name, 0.0)
        self._refresh_install_controls()
        threading.Thread(target=self._install_worker, args=(name,),
                         daemon=True).start()

    def _install_worker(self, name):
        last = [0.0]

        def emit(text, pct=None, force=False):
            now = time.time()
            if not force and now - last[0] < 0.25:
                return
            last[0] = now
            self.post(self._set_install_progress, text, pct)

        try:
            app_exe, srv_exe = find_ollama_exes()
            if not ollama_alive():
                if not (app_exe or srv_exe):
                    emit("正在下载 Ollama 安装包（约 2 GB）…", 1.0, True)

                    def ol_prog(text, frac):
                        pct = (2.0 + 38.0 * frac) if frac is not None else None
                        emit(text, pct)

                    ok, msg = install_ollama(ol_prog)
                    if not ok:
                        raise RuntimeError(msg)
                emit("正在启动 Ollama…", 40.0, True)
                ok, msg = ensure_ollama(timeout=45)
                if not ok:
                    raise RuntimeError(msg)
            emit("正在下载模型 %s…" % name, 42.0, True)

            def pull_prog(status, frac, done, tot):
                if frac is not None and tot:
                    pct = 42.0 + 56.0 * frac
                    text = ("下载 %s：%.1f%%（%.2f / %.2f GB）"
                            % (name, frac * 100.0, done / 1073741824.0,
                               tot / 1073741824.0))
                    emit(text, pct)
                else:
                    emit("下载 %s：%s" % (name, status or "准备中"), None,
                         True)

            pull_ollama_model(name, pull_prog)
            emit("正在确认模型列表…", 99.0, True)
            models = list(self.client.list_models() or [])
            if name not in models:
                models.append(name)
            self.post(self._install_finished, True, name, models, "")
        except Exception as exc:
            self.post(self._install_finished, False, name, None, str(exc))

    def _install_finished(self, ok, name, models, err):
        self._install_busy = False
        self._install_model = ""
        self._install_text = ""
        try:
            self.rec_prog_wrap.pack_forget()
        except Exception:
            pass
        if ok:
            try:
                self._apply_models(models)
                if name in (self.model_values or []):
                    self._pick_model(name)
            except Exception:
                pass
            self._rebuild_recommendations()
            self.rec_status_var.set(
                "✓ %s 已安装并切换到该模型，返回对话即可使用" % name)
            self.status_var.set("已安装模型 %s" % name)
        else:
            self._rebuild_recommendations()
            msg = "安装失败：%s" % (err or "未知错误")
            self.rec_status_var.set(msg)
            self.status_var.set(msg)
            try:
                from tkinter import messagebox
                messagebox.showerror(
                    "安装失败", "安装 %s 失败：\n%s" % (name, err),
                    parent=self.root)
            except Exception:
                pass

    def _copy_pull(self, name):
        cmd = "ollama pull %s" % name
        ok = set_clipboard(cmd)
        self.rec_status_var.set(("已复制到剪贴板：" if ok else "请手动执行：") + cmd)

    # ---------------- 本地软件允许清单

    def _on_apps_wheel(self, event):
        try:
            self.app_canvas.yview_scroll(int(-event.delta / 120), "units")
        except Exception:
            pass

    def _render_app_rows(self):
        if not getattr(self, "app_rows_box", None):
            return
        tk = self.tk
        s = self.scale
        for w in self.app_rows_box.winfo_children():
            w.destroy()
        q = ""
        try:
            q = (self.app_search_var.get() or "").strip().lower()
        except Exception:
            pass
        shown = 0
        for app in self.local_apps:
            name, path = app["name"], app["path"]
            if q and q not in name.lower() and q not in path.lower():
                continue
            row = tk.Frame(self.app_rows_box, bg=C.PANEL)
            row.pack(fill="x", pady=(int(2 * s), 0))
            var = self.app_checks.get(path)
            FlatCheck(row, text=name, variable=var,
                      command=self._save_apps).pack(anchor="w")
            short = path if len(path) <= 64 else path[:26] + " … " + path[-34:]
            tk.Label(row, text=short, bg=C.PANEL, fg=C.MUTED,
                     font=(UI_FONT, 7), anchor="w").pack(
                anchor="w", padx=(int(24 * s), 0))
            tk.Frame(self.app_rows_box, bg=C.BORDER, height=1).pack(
                fill="x", pady=(int(2 * s), 0))
            shown += 1
        if not shown:
            tk.Label(self.app_rows_box,
                     text=("没有匹配的软件" if self.local_apps else
                           "还没扫描到可调用的软件，点「重新扫描」试试"),
                     bg=C.PANEL, fg=C.MUTED, font=(UI_FONT, 9)).pack(
                anchor="w", pady=(int(8 * s), 0))

    def _update_apps_state(self):
        if not getattr(self, "apps_state_var", None):
            return
        total = len(self.local_apps)
        checked = 0
        for app in self.local_apps:
            var = self.app_checks.get(app["path"])
            if var is not None and var.get():
                checked += 1
        if not total:
            text = "没扫描到可调用软件，点「重新扫描」"
        else:
            text = "识别到 %d 个可调用软件 · 已勾选 %d 个" % (total, checked)
        if not self.app_allow_var.get():
            text += "（总开关关闭，AI 目前不能启动任何软件）"
        else:
            text += "（AI 只能启动勾选的这些）"
        self.apps_state_var.set(text)

    def _apply_local_apps(self, apps):
        self.local_apps = apps or []
        self.apps_scanned = True
        saved = set()
        for a in self.allowed_apps or []:
            p = a.get("path") if isinstance(a, dict) else ""
            if p and os.path.isfile(p):
                saved.add(os.path.normcase(os.path.abspath(p)))
        self.app_checks = {}
        for app in self.local_apps:
            key = app["path"]
            norm = os.path.normcase(os.path.abspath(key))
            self.app_checks[key] = self.tk.BooleanVar(value=norm in saved)
        self._render_app_rows()
        self._update_apps_state()

    def refresh_local_apps(self):
        if not getattr(self, "apps_state_var", None):
            return
        self.apps_state_var.set("正在扫描本机软件（注册表 + 常见安装目录）…")

        def work():
            apps = detect_local_apps()
            self.post(self._apply_local_apps, apps)

        threading.Thread(target=work, daemon=True).start()

    def _save_apps(self):
        if not getattr(self, "app_allow_var", None):
            return
        checked = []
        for app in self.local_apps:
            var = self.app_checks.get(app["path"])
            if var is not None and var.get():
                checked.append({"name": app["name"], "path": app["path"]})
        self.allow_local_apps = bool(self.app_allow_var.get())
        self.allowed_apps = checked
        cfg = load_config()
        cfg["allow_local_apps"] = self.allow_local_apps
        cfg["allowed_apps"] = checked
        save_config(cfg)
        self.status_var.set("软件授权已保存：已勾选 %d 个，总开关%s" % (
            len(checked), "开" if self.allow_local_apps else "关"))
        self._update_apps_state()

    # ---------------- 日志与指标

    def _load_usage_rows(self):
        """读全部历史用量（最多留最近 5000 行），用于按模型累计。"""
        rows = []
        try:
            with open(LOG_FILE, "r", encoding="utf-8-sig", newline="") as f:
                for r in csv.DictReader(f):
                    rows.append(r)
                    if len(rows) > 5000:
                        rows.pop(0)
        except Exception:
            return []
        return rows

    @staticmethod
    def _short_model(name):
        n = (name or "").split("/")[-1]
        if n.startswith("qwen") and "-" in n:
            n = n.split("-", 1)[1]          # qwen2.5-coder:7b -> coder:7b
        elif n.startswith("qwen") and ":" in n:
            n = "qwen" + n[n.find(":"):]    # qwen3.5:9b -> qwen:9b
        return n[:14]

    @staticmethod
    def _fmt_speed(v):
        """速度太大时用 k 缩写，免得一行放不下。"""
        try:
            v = float(v)
        except Exception:
            return "-"
        if v >= 10000:
            return "%.0fk" % (v / 1000.0)
        if v >= 1000:
            return "%.1fk" % (v / 1000.0)
        return "%.1f" % v

    @staticmethod
    def _fmt_args(args, limit=240):
        """对话区只显示工具参数的开头，免得一大段代码把界面刷满。"""
        try:
            s = json.dumps(args, ensure_ascii=False)
        except Exception:
            s = str(args)
        s = s.replace("\\n", " ⏎ ").replace("\n", " ⏎ ")
        if len(s) > limit:
            s = s[:limit] + "…（共 %d 字符）" % len(s)
        return s

    def _refresh_usage_panel(self):
        try:
            for iid in self.usage_tree.get_children():
                self.usage_tree.delete(iid)
            for r in reversed(self.usage_rows[-8:]):
                try:
                    values = (
                        (r.get("time") or "")[11:19],
                        self._short_model(r.get("model") or ""),
                        "{:,}".format(int(float(r.get("prompt_tokens") or 0))),
                        "{:,}".format(int(float(r.get("output_tokens") or 0))),
                        "%.1f" % float(r.get("decode_tps") or 0),
                    )
                except Exception:
                    continue
                self.usage_tree.insert("", "end", values=values)

            t = self.totals
            self.usage_total_var.set("本次 %d 轮 · %s tok" % (
                t["turns"], "{:,}".format(t["in"] + t["out"])))

            # 按模型累计（读的是 agent_log.csv 全部历史）
            agg = {}
            for r in self.usage_rows:
                name = self._short_model(r.get("model") or "?")
                a = agg.setdefault(name, {"turns": 0, "tok": 0,
                                          "dec": 0.0, "dn": 0,
                                          "pre": 0.0, "pn": 0})
                a["turns"] += 1
                a["tok"] += int(float(r.get("prompt_tokens") or 0)) + \
                            int(float(r.get("output_tokens") or 0))
                d = float(r.get("decode_tps") or 0)
                if d > 0:
                    a["dec"] += d
                    a["dn"] += 1
                p = float(r.get("prefill_tps") or 0)
                if p > 0:
                    a["pre"] += p
                    a["pn"] += 1
            items = sorted(agg.items(), key=lambda kv: kv[1]["tok"],
                           reverse=True)
            cands = []
            for name, a in items[:2]:
                speed = self._fmt_speed(a["dec"] / a["dn"]) if a["dn"] else "-"
                pre = self._fmt_speed(a["pre"] / a["pn"]) if a["pn"] else "-"
                tok = "{:,}".format(a["tok"])
                cands.append([
                    "%s 累计 %d 轮 · %s tok · 生成均 %s · 预填均 %s t/s" % (
                        name, a["turns"], tok, speed, pre),
                    "%s %d轮 · %s tok · 生成%s · 预填%s t/s" % (
                        name, a["turns"], tok, speed, pre),
                    "%s %d轮 · %s · %s/%s t/s" % (
                        name, a["turns"], tok, speed, pre),
                ])
            if len(items) > 2 and cands:
                extra = "  (+%d 模型)" % (len(items) - 2)
                cands[min(1, len(cands) - 1)] = [
                    c + extra for c in cands[min(1, len(cands) - 1)]]
            while len(cands) < 2:
                cands.append([])
            self._model_line_cands = cands
            for i, var in enumerate(getattr(self, "model_usage_vars", [])):
                if not self._model_line_cands[i]:
                    var.set("")
            self._apply_model_lines()
        except Exception:
            pass

    def _apply_model_lines(self):
        """按标签实际宽度挑一档能放下的写法，避免被右边界截断。"""
        try:
            from tkinter import font as tkfont
        except Exception:
            return
        for i, lab in enumerate(getattr(self, "model_usage_labels", [])):
            cands = (getattr(self, "_model_line_cands", []) or [[], []])[i]
            var = self.model_usage_vars[i]
            if not cands:
                var.set("")
                continue
            try:
                avail = lab.winfo_width()
                if avail <= 1:
                    avail = lab.master.winfo_width() - 20
                f = tkfont.Font(font=lab.cget("font"))
                text = cands[-1]
                for c in cands:
                    if f.measure(c) <= avail:
                        text = c
                        break
                var.set(text)
            except Exception:
                var.set(cands[0])

    @staticmethod
    def _new_totals():
        return {"turns": 0, "in": 0, "out": 0, "dec_sum": 0.0, "dec_n": 0,
                "pre_sum": 0.0, "pre_n": 0, "peak": 0, "last_tok": 0, "last_in": 0}

    def record(self, metrics, preview, model):
        info = self.sysinfo or {}
        row = {
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "model": model,
            "prompt_tokens": metrics["prompt_tokens"],
            "output_tokens": metrics["output_tokens"],
            "prefill_tps": metrics["prefill_tps"],
            "decode_tps": metrics["decode_tps"],
            "total_sec": metrics["total_sec"],
            "cpu_pct": info.get("cpu", ""),
            "ram_pct": info.get("ram_pct", ""),
            "gpu_pct": "" if info.get("gpu") is None else info.get("gpu"),
            "vram_used_gb": "" if not info.get("vram_used") else info.get("vram_used"),
            "prompt": (preview or "").replace("\n", " ")[:80],
        }
        header = ["time", "model", "prompt_tokens", "output_tokens",
                  "prefill_tps", "decode_tps", "total_sec",
                  "cpu_pct", "ram_pct", "gpu_pct", "vram_used_gb", "prompt"]
        new_file = not os.path.exists(LOG_FILE)
        try:
            with open(LOG_FILE, "a", encoding="utf-8-sig", newline="") as f:
                w = csv.DictWriter(f, header)
                if new_file:
                    w.writeheader()
                w.writerow(row)
            self.log_rows += 1
        except Exception:
            pass

        t = self.totals
        t["turns"] += 1
        t["in"] += metrics["prompt_tokens"]
        t["out"] += metrics["output_tokens"]
        if metrics["decode_tps"] > 0:
            t["dec_sum"] += metrics["decode_tps"]
            t["dec_n"] += 1
        if metrics["prefill_tps"] > 0:
            t["pre_sum"] += metrics["prefill_tps"]
            t["pre_n"] += 1
        one = metrics["prompt_tokens"] + metrics["output_tokens"]
        t["last_tok"] = one
        t["peak"] = max(t.get("peak", 0), one)
        # 最后一次请求的输入量 ≈ 当前上下文占用
        self._ctx_used = int(metrics["prompt_tokens"])
        t["last_in"] = self._ctx_used

        self.usage_rows.append(row)
        self.usage_rows = self.usage_rows[-5000:]
        self.post(self._refresh_usage_panel)

    def update_metrics_ui(self, metrics):
        t = self.totals
        self.stat_vars["turns"].set(str(t["turns"]))
        self.stat_vars["in"].set("{:,}".format(int(metrics["prompt_tokens"])))
        self.stat_vars["out"].set("{:,}".format(int(metrics["output_tokens"])))
        self.stat_vars["total_tok"].set("{:,}".format(
            int(metrics["prompt_tokens"] + metrics["output_tokens"])))
        total_tok = t["in"] + t["out"]
        self.stat_vars["avg_tok"].set(
            "{:,}".format(int(total_tok / t["turns"])) if t["turns"] else "-")
        self.stat_vars["last_dec"].set("%.2f t/s" % metrics["decode_tps"])
        self.stat_vars["avg_dec"].set(
            "%.2f t/s" % (t["dec_sum"] / t["dec_n"]) if t["dec_n"] else "-")
        self.stat_vars["last_sec"].set("%.2f s" % metrics["total_sec"])
        self._refresh_conv_card()

    def _refresh_conv_card(self):
        """右侧「本次对话用量」：会话内累计 token + 上下文占用。"""
        try:
            t = self.totals
            total = int(t["in"] + t["out"])
            self.conv_total_var.set("{:,}".format(total))
            self.conv_sub_var.set("输入 {:,} · 输出 {:,} · {} 轮".format(
                int(t["in"]), int(t["out"]), int(t["turns"])))
            self.conv_rows["avg_turn"].set(
                "{:,}".format(int(total / t["turns"])) if t["turns"] else "-")
            self.conv_rows["last_tok"].set(
                "{:,}".format(int(t.get("last_tok", 0))) if t["turns"] else "-")
            self.conv_rows["avg_dec"].set(
                "%.2f t/s" % (t["dec_sum"] / t["dec_n"]) if t["dec_n"] else "-")
            self.conv_rows["avg_pre"].set(
                self._fmt_speed(t["pre_sum"] / t["pre_n"]) if t.get("pre_n") else "-")

            ctx = 0
            try:
                ctx = auto_num_ctx(self._ctx_cache.get(self.model_var.get(), 0),
                                   self._ctx_size.get(self.model_var.get(), 0))
            except Exception:
                ctx = 0
            self._ctx_max = ctx
            used = int(self._ctx_used)
            pct = 0.0
            if ctx and used:
                pct = min(100.0, used * 100.0 / ctx)
                self.ctx_text_var.set("上下文 %s / %s（%.0f%%）" % (
                    self._fmt_speed(used), self._fmt_ctx(ctx), pct))
            elif used:
                self.ctx_text_var.set("上下文已用 %s token" % self._fmt_speed(used))
            else:
                self.ctx_text_var.set("上下文占用 -")
            self._draw_ctx_bar()
            self._draw_ctx_ring()
            # DSH 风格底部统计胶囊
            stat_var = getattr(self, "pill_stat_var", None)
            usage_var = getattr(self, "pill_usage_var", None)
            if stat_var is not None:
                if t.get("turns", 0):
                    avg_dec = (t["dec_sum"] / t["dec_n"]) if t.get("dec_n") else 0.0
                    stat_var.set("%d 步 · 平均 %.1f t/s" % (
                        int(t["turns"]), avg_dec))
                else:
                    stat_var.set("0 步 · 生成 - t/s")
            if usage_var is not None:
                if ctx:
                    usage_var.set("%s tok · 上下文 %.0f%%" % (
                        self._fmt_speed(total), pct))
                else:
                    usage_var.set("%s tok · 上下文 -" % self._fmt_speed(total))
        except Exception:
            pass

    def _draw_ctx_bar(self):
        try:
            cv = getattr(self, "ctx_bar", None)
            if cv is None:
                return
            w = cv.winfo_width() or 200
            h = cv.winfo_height() or 6
            cv.delete("all")
            cv.create_rectangle(0, 0, w, h, fill=C.TRACK, outline="")
            if not self._ctx_max:
                return
            ratio = max(0.0, min(1.0, self._ctx_used / float(self._ctx_max)))
            if ratio <= 0:
                return
            color = C.ACCENT if ratio < 0.75 else (C.ORANGE if ratio < 0.9 else C.RED)
            cv.create_rectangle(0, 0, max(2, int(w * ratio)), h,
                                fill=color, outline="")
        except Exception:
            pass

    def open_log(self):
        d = _output_root()
        if d:
            os.startfile(d)
            self.status_var.set("已打开产物目录：%s" % d)
        else:
            os.startfile(BASE_DIR)

    def show_usage(self):
        """token 用量明细窗口，数据来自 agent_log.csv。"""
        tk, ttk = self.tk, self.ttk

        win = tk.Toplevel(self.root)
        win.title("Token 用量明细")
        win.configure(bg=C.BG)
        w = int(820 * self.scale)
        h = int(540 * self.scale)
        win.geometry("%dx%d" % (w, h))
        win.transient(self.root)
        win.update_idletasks()
        try:
            rx, ry = self.root.winfo_rootx(), self.root.winfo_rooty()
            rw, rh = self.root.winfo_width(), self.root.winfo_height()
            win.geometry("+%d+%d" % (max(0, rx + (rw - w) // 2),
                                     max(0, ry + (rh - h) // 2)))
        except Exception:
            pass
        win.bind("<Escape>", lambda e: win.destroy())
        enable_dark_titlebar(win)
        win.after(150, lambda: enable_dark_titlebar(win))

        head = tk.Frame(win, bg=C.BG, padx=int(14 * self.scale), pady=int(10 * self.scale))
        head.pack(fill="x")
        tk.Label(head, text="Token 用量明细", bg=C.BG, fg=C.TEXT,
                 font=(UI_FONT, 12, "bold")).pack(anchor="w")
        summary = tk.StringVar(value="")
        tk.Label(head, textvariable=summary, bg=C.BG, fg=C.MUTED,
                 font=(UI_FONT, 9)).pack(anchor="w", pady=(int(4 * self.scale), 0))

        style = ttk.Style(win)
        style.configure("Usage.Treeview", background=C.PANEL, fieldbackground=C.PANEL,
                        foreground=C.TEXT, rowheight=int(24 * self.scale),
                        borderwidth=0, font=(UI_FONT, 9))
        style.configure("Usage.Treeview.Heading", background=C.PANEL2,
                        foreground=C.MUTED, relief="flat", font=(UI_FONT, 9))
        style.map("Usage.Treeview", background=[("selected", C.ACCENT_SOFT)],
                  foreground=[("selected", C.TEXT)])

        wrap = tk.Frame(win, bg=C.PANEL, highlightthickness=1,
                        highlightbackground=C.BORDER)
        wrap.pack(fill="both", expand=True, padx=int(14 * self.scale))

        cols = ("time", "model", "ptok", "otok", "pre", "dec", "sec")
        titles = {"time": "时间", "model": "模型", "ptok": "输入 token",
                  "otok": "输出 token", "pre": "预填充 t/s", "dec": "生成 t/s", "sec": "耗时 s"}
        tree = ttk.Treeview(wrap, columns=cols, show="headings",
                            style="Usage.Treeview", height=12)
        for key in cols:
            tree.heading(key, text=titles[key])
            tree.column(key, width=int(96 * self.scale), anchor="center")
        tree.column("time", width=int(150 * self.scale))
        tree.column("model", width=int(150 * self.scale))

        sb = ttk.Scrollbar(wrap, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        rows = []
        if os.path.exists(LOG_FILE):
            try:
                with open(LOG_FILE, "r", encoding="utf-8-sig", newline="") as f:
                    rows = list(csv.DictReader(f))
            except Exception:
                rows = []

        total_in = total_out = 0
        total_sec = 0.0
        dec_sum, dec_n = 0.0, 0
        magg = {}
        for row in rows:
            try:
                ptok = int(float(row.get("prompt_tokens") or 0))
                otok = int(float(row.get("output_tokens") or 0))
                sec = float(row.get("total_sec") or 0)
                pre = float(row.get("prefill_tps") or 0)
                dec = float(row.get("decode_tps") or 0)
            except Exception:
                continue
            total_in += ptok
            total_out += otok
            total_sec += sec
            if dec > 0:
                dec_sum += dec
                dec_n += 1
            name = row.get("model", "") or "?"
            a = magg.setdefault(name, {"turns": 0, "tok": 0, "pin": 0, "pout": 0,
                                       "dec": 0.0, "dn": 0, "pre": 0.0, "pn": 0})
            a["turns"] += 1
            a["tok"] += ptok + otok
            a["pin"] += ptok
            a["pout"] += otok
            if dec > 0:
                a["dec"] += dec
                a["dn"] += 1
            if pre > 0:
                a["pre"] += pre
                a["pn"] += 1
            tree.insert("", "end", values=(
                row.get("time", ""), row.get("model", ""),
                "{:,}".format(ptok), "{:,}".format(otok),
                "%.1f" % pre, "%.1f" % dec, "%.2f" % sec))

        # 每个模型一行累计：总 token + 平均生成 / 平均预填充
        for name, a in sorted(magg.items(), key=lambda kv: kv[1]["tok"],
                              reverse=True)[:4]:
            dec_avg = self._fmt_speed(a["dec"] / a["dn"]) if a["dn"] else "-"
            pre_avg = self._fmt_speed(a["pre"] / a["pn"]) if a["pn"] else "-"
            tk.Label(head,
                     text="%s：%d 轮 · 合计 %s tok（输入 %s / 输出 %s）· "
                          "生成均 %s t/s · 预填均 %s t/s" % (
                              name, a["turns"], "{:,}".format(a["tok"]),
                              "{:,}".format(a["pin"]), "{:,}".format(a["pout"]),
                              dec_avg, pre_avg),
                     bg=C.BG, fg=C.MUTED, font=(MONO_FONT, 9)).pack(
                anchor="w", pady=(int(2 * self.scale), 0))

        if rows:
            summary.set("共 %d 轮 · 输入 %s tok · 输出 %s tok · 合计 %s tok · "
                        "平均生成 %.1f t/s · 累计耗时 %.1f s" % (
                            len(rows), "{:,}".format(total_in), "{:,}".format(total_out),
                            "{:,}".format(total_in + total_out),
                            (dec_sum / dec_n) if dec_n else 0, total_sec))
        else:
            summary.set("还没有记录，先和模型聊一轮就会写进 agent_log.csv")
            tree.insert("", "end", values=("（暂无数据）", "", "", "", "", "", ""))

        foot = tk.Frame(win, bg=C.BG, padx=int(14 * self.scale), pady=int(10 * self.scale))
        foot.pack(fill="x")
        ttk.Button(foot, text="打开 CSV", style="Ghost.TButton",
                   command=self.open_log).pack(side="left")
        ttk.Button(foot, text="关闭", style="Ghost.TButton",
                   command=win.destroy).pack(side="right")

    # ---------------- 对话区渲染

    def post(self, fn, *args):
        """工作线程安全地修改界面：统一投递到主线程执行。"""
        try:
            self.root.after(0, lambda: fn(*args))
        except Exception:
            pass

    def append(self, text, tag="body"):
        # 英文界面下翻译系统提示、标签等固定文案；不翻译流式回答正文
        if UI_LANG == "en" and tag in ("role_sys", "hint", "role_user", "role_agent"):
            text = tr(text)
        # 只有本来就在底部才跟着滚；用户翻历史时不会被新输出强行拉回去
        stick = self._chat_at_bottom()
        if tag == "role_agent":
            self._md_mode = True
            self._md_block_start = None
        elif tag in ("role_user", "role_sys"):
            self._md_mode = False
            self._md_block_start = None
        self.chat.configure(state="normal")
        if tag == "body" and self._md_mode and self._md_block_start is None:
            self._md_block_start = self.chat.index("end-1c")
        self.chat.insert("end", text, tag)
        if stick:
            self.chat.see("end")
        self.chat.configure(state="disabled")

    # ---------------- Markdown 渲染（回答里的 **加粗**、代码块、标题、列表）

    @staticmethod
    def _md_runs(line):
        """把一行拆成 (文字, 样式) 段，只认 **加粗** 和 `行内代码`。"""
        out, buf, i = [], "", 0
        while i < len(line):
            if line.startswith("**", i):
                j = line.find("**", i + 2)
                if j > i + 2:
                    if buf:
                        out.append((buf, None))
                        buf = ""
                    out.append((line[i + 2:j], "md_bold"))
                    i = j + 2
                    continue
            if line[i] == "`":
                j = line.find("`", i + 1)
                if j > i + 1:
                    if buf:
                        out.append((buf, None))
                        buf = ""
                    out.append((line[i + 1:j], "md_inline_code"))
                    i = j + 1
                    continue
            buf += line[i]
            i += 1
        if buf:
            out.append((buf, None))
        return out

    def _md_put(self, text, tags):
        if text:
            self.chat.insert("end", text, tuple(tags))

    def _md_render_text(self, text):
        """把一段完整 Markdown 插到聊天区末尾（调用前 chat 必须是 normal）。"""
        in_code = False
        for line in text.splitlines(True):
            raw = line.rstrip("\r\n")
            newline = "\n" if line.endswith(("\n", "\r")) else ""
            stripped = raw.strip()
            if stripped.startswith("```") or stripped.startswith("~~~"):
                in_code = not in_code
                continue
            if in_code:
                self._md_put("  " + raw + "\n", ("body", "md_code"))
                continue
            if not raw:
                self._md_put("\n", ("body",))
                continue
            m = re.match(r"^(#{1,4})\s+(.*)$", raw)
            if m:
                level = min(3, len(m.group(1)))
                plain = re.sub(r"\*\*(.+?)\*\*", r"\1", m.group(2))
                plain = plain.replace("`", "")
                self._md_put(plain + "\n", ("body", "md_h%d" % level))
                continue
            m = re.match(r"^\s*[-*+]\s+(.*)$", raw)
            if m:
                self._md_put("• ", ("body", "md_li"))
                for run, style in self._md_runs(m.group(1)):
                    self._md_put(run, ("body", "md_li") + ((style,) if style else ()))
                self._md_put("\n", ("body", "md_li"))
                continue
            m = re.match(r"^\s*\d+[.)]\s+", raw)
            if m:
                self._md_put(raw, ("body", "md_li"))
                self._md_put("\n", ("body", "md_li"))
                continue
            m = re.match(r"^>\s?(.*)$", raw)
            if m:
                for run, style in self._md_runs(m.group(1)):
                    self._md_put(run, ("body", "md_quote")
                                 + ((style,) if style else ()))
                self._md_put("\n", ("body", "md_quote"))
                continue
            for run, style in self._md_runs(raw):
                self._md_put(run, ("body",) + ((style,) if style else ()))
            if newline:
                self._md_put("\n", ("body",))

    def _append_md_message(self, text):
        """历史回放用：整条助手消息一次性按 Markdown 插入。"""
        stick = self._chat_at_bottom()
        try:
            self.chat.configure(state="normal")
            self._md_render_text(text)
            if stick:
                self.chat.see("end")
        finally:
            self.chat.configure(state="disabled")
            self._md_mode = False
            self._md_block_start = None

    def _format_md_block(self, text):
        """流式输出结束后，把刚写的那段原文替换成排版后的版本。"""
        start = self._md_block_start
        self._md_block_start = None
        self._md_mode = False
        if not start or not str(text or "").strip():
            return
        try:
            stick = self._chat_at_bottom()
            self.chat.configure(state="normal")
            idx = self.chat.index(start)
            self.chat.delete(idx, "end-1c")
            self._md_render_text(str(text).rstrip() + "\n")
            if stick:
                self.chat.see("end")
        except Exception:
            pass
        finally:
            try:
                self.chat.configure(state="disabled")
            except Exception:
                pass

    # ---------------- 聊天区右键菜单 / 导出 / 重新生成

    def _build_chat_menu(self):
        tk = self.tk
        self.chat_menu = tk.Menu(self.root, tearoff=0, bg=C.PANEL, fg=C.TEXT,
                                 activebackground=C.ACCENT, activeforeground="#ffffff",
                                 bd=0, font=(UI_FONT, 9))
        self.chat_menu.add_command(label="复制选中", command=self._copy_selection)
        self.chat_menu.add_command(label="复制最后一条回答", command=self._copy_last_answer)
        self.chat_menu.add_separator()
        self.chat_menu.add_command(label="重新生成上一条", command=self._regenerate_last)
        self.chat_menu.add_command(label="导出对话为 Markdown", command=self.export_chat)
        self.chat_menu.add_separator()
        self.chat_menu.add_command(label="全选", command=self._select_all_chat)
        self.chat.bind("<Button-3>", self._popup_chat_menu)
        try:
            self.root.bind("<Control-r>", lambda e: (self._regenerate_last(), "break")[1])
        except Exception:
            pass

    def _popup_chat_menu(self, event):
        try:
            self.chat_menu.tk_popup(event.x_root, event.y_root)
        finally:
            try:
                self.chat_menu.grab_release()
            except Exception:
                pass

    def _select_all_chat(self):
        try:
            self.chat.tag_add("sel", "1.0", "end-1c")
            self.chat.focus_set()
        except Exception:
            pass

    def _copy_selection(self):
        try:
            text = self.chat.get("sel.first", "sel.last")
        except Exception:
            text = ""
        if not text:
            self.status_var.set("先选中要复制的文字")
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.status_var.set("已复制选中内容（%d 字）" % len(text))

    def _last_answer_text(self):
        for m in reversed(self.history[1:]):
            if m.get("role") == "assistant":
                content = m.get("content") or ""
                _calls, shown = extract_text_tool_calls(content)
                return (shown or content).strip()
        return ""

    def _copy_last_answer(self):
        text = self._last_answer_text()
        if not text:
            self.status_var.set("还没有可复制的回答")
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.status_var.set("已复制最后一条回答（%d 字）" % len(text))

    def _regenerate_last(self):
        if self.busy:
            self.status_var.set("正在生成，先停止再重试")
            return
        idx = None
        for i in range(len(self.history) - 1, 0, -1):
            if self.history[i].get("role") == "user":
                idx = i
                break
        if idx is None:
            self.status_var.set("没有可重新生成的问题")
            return
        question = self.history[idx].get("content") or ""
        del self.history[idx + 1:]
        self._render_history()
        self._turn_log_start = idx
        tid, evt = self._begin_turn()
        self._set_busy(True)
        opts = (self.model_var.get().strip() or DEFAULT_CHAT_MODEL,
                bool(self.plan_var.get()), bool(self.shell_var.get()))
        self.memory_model = opts[0]
        target = parse_target_chars(question)
        if target and not opts[1]:
            threading.Thread(target=self._long_turn,
                             args=(question, opts, target, tid, evt),
                             daemon=True).start()
        else:
            threading.Thread(target=self._agent_turn,
                             args=(question, opts, tid, evt), daemon=True).start()

    def _conversation_markdown(self):
        lines = ["# %s" % self.session_name, "",
                 "> 导出时间：%s" % self._now(), ""]
        for m in self.history[1:]:
            role = m.get("role")
            content = (m.get("content") or "").strip()
            if not content:
                continue
            if content.startswith("【工具 ") and "返回】" in content[:40]:
                continue
            if role == "user":
                lines += ["## 你", "", content, ""]
            elif role == "assistant":
                calls, shown = extract_text_tool_calls(content)
                text = (shown or content).strip() if calls else content
                if text:
                    lines += ["## 助手", "", text, ""]
        return "\n".join(lines)

    def export_chat(self):
        text = self._conversation_markdown()
        if len(text.strip()) < 40:
            self.status_var.set("对话还是空的，没什么可导出")
            return
        root_dir = _output_root() or CHATLOG_DIR or os.path.join(BASE_DIR, "chats")
        try:
            os.makedirs(root_dir, exist_ok=True)
            name = "%s_%s.md" % (_safe_folder_name(self.session_name),
                                 datetime.now().strftime("%Y%m%d_%H%M%S"))
            path = os.path.join(root_dir, name)
            with open(path, "w", encoding="utf-8") as f:
                f.write(text)
        except Exception as e:
            self.status_var.set("导出失败：%s" % e)
            return
        self.append("已导出对话：%s\n" % path, "hint")
        self.status_var.set("已导出到 %s" % path)
        try:
            os.startfile(root_dir)
        except Exception:
            pass

    def push_token(self, piece):
        if self.stop_evt.is_set() or not self.busy:
            return
        with self._buf_lock:
            self.token_buf.append(piece)
        if getattr(self, "_think_active", False):
            self._think_active = False
            self.post(self._think_finish)

    def push_think(self, piece):
        if self.stop_evt.is_set() or not self.busy:
            return
        with self._buf_lock:
            self.think_buf.append(piece)

    def _flush_pending(self):
        with self._buf_lock:
            think = "".join(self.think_buf)
            self.think_buf.clear()
            text = "".join(self.token_buf)
            self.token_buf.clear()
        if think:
            self._append_think(think)
        if text:
            self._close_think_line()
            self._stream_content_seen = True
            if not self.head_printed:
                self.head_printed = True
                self.append("助手\n", "role_agent")
            self.append(text, "body")

    # ---- 思考过程（支持 thinking 的模型会流式返回 reasoning 内容）

    def _chat_at_bottom(self):
        try:
            return self.chat.yview()[1] >= 0.999
        except Exception:
            return True

    def _think_mark_set(self, index, gravity="left"):
        try:
            self.chat.mark_set(self._think_hdr_mark, index)
            self.chat.mark_gravity(self._think_hdr_mark, gravity)
        except Exception:
            pass

    def _think_begin(self):
        if not getattr(self, "show_think", True):
            self._think_active = False
            return
        try:
            if getattr(self, "_think_t0", None):
                self._think_finish()      # 上一步没等到内容，先把计时收尾
            self._think_active = False
            if not self.head_printed:
                self.head_printed = True
                self.append("助手\n", "role_agent")
            self.chat.configure(state="normal")
            # 用 mark 记住标题位置：上面删了行/内容后 mark 会跟着移动，不会像
            # 行号字符串那样越界被钳到末尾，导致每次刷新都往后面追加文字。
            self._think_mark_set("end-1c", "left")
            self.chat.insert("end", "思考中 0.0s\n", "think")
            self.chat.see("end")
            self.chat.configure(state="disabled")
            self._think_hdr = self._think_hdr_mark
            self._think_t0 = time.time()
            self._think_has_text = False
            self._need_gap = False
            self._think_body_started = False
            self._think_active = True
            self._think_tick_id += 1
            tid = self._think_tick_id
            self.root.after(120, lambda: self._think_tick(tid))
        except Exception:
            self._think_active = False

    def _set_think_header(self, text):
        try:
            if not getattr(self, "_think_hdr", None):
                return
            try:
                start = self.chat.index(self._think_hdr_mark)
            except Exception:
                return
            end = self.chat.index("%s lineend" % start)
            if self.chat.compare(end, "<=", start):
                return
            # 只在 mark 还压着「think」样式的标题行时才改，避免误改正文
            try:
                if "think" not in self.chat.tag_names(start):
                    return
            except Exception:
                return
            at_bottom = self._chat_at_bottom()
            self.chat.configure(state="normal")
            self.chat.delete(start, end)
            self.chat.insert(start, text, "think")
            self.chat.configure(state="disabled")
            if at_bottom:
                self.chat.see("end")
        except Exception:
            pass

    def _think_tick(self, tid=None):
        if not getattr(self, "_think_active", False):
            return
        if tid is not None and tid != self._think_tick_id:
            return
        if not getattr(self, "busy", False) or self.stop_evt.is_set():
            self._think_active = False
            return
        elapsed = max(0.0, time.time() - (self._think_t0 or time.time()))
        self._set_think_header("思考中 %.1fs" % elapsed)
        try:
            self.status_var.set("思考中 %.1fs" % elapsed)
        except Exception:
            pass
        if getattr(self, "_think_active", False):
            try:
                self.root.after(120, lambda: self._think_tick(tid))
            except Exception:
                pass

    def _think_finish(self):
        if not getattr(self, "_think_t0", None):
            return
        self._think_active = False
        elapsed = max(0.0, time.time() - self._think_t0)
        if getattr(self, "_think_has_text", False):
            self._set_think_header("思考过程 · 用时 %.1fs" % elapsed)
        elif elapsed < 1.0:
            # 没思考输出的模型、首字又很快：这一行没用，直接删掉
            self._remove_think_header()
        else:
            self._set_think_header("等待首字 · %.1fs" % elapsed)
        self._think_t0 = None

    def _remove_think_header(self):
        try:
            if not getattr(self, "_think_hdr", None):
                return
            start = self.chat.index(self._think_hdr_mark)
            end = self.chat.index("%s + 1 line" % start)
            self.chat.configure(state="normal")
            self.chat.delete(start, end)
            self.chat.configure(state="disabled")
        except Exception:
            pass

    def _append_think(self, text):
        self._think_has_text = True
        self._need_gap = True
        prefix = "" if getattr(self, "_think_body_started", False) else "│ "
        self._think_body_started = True
        self.append(prefix + text, "think_body")

    def _close_think_line(self):
        """思考正文后面要换行，否则回答会接在灰色思考文字同一行。"""
        if not getattr(self, "_need_gap", False):
            return
        self._need_gap = False
        try:
            if self.chat.get("end-2c", "end-1c") != "\n":
                self.append("\n", "body")
        except Exception:
            pass

    def _flush_tokens(self):
        try:
            self._flush_pending()
        except Exception:
            pass
        try:
            self.root.after(50, self._flush_tokens)
        except Exception:
            pass

    def _ensure_content(self, text):
        """非流式兜底：模型没吐 token 时把完整内容补上。"""
        self._flush_pending()
        if text and not getattr(self, "_stream_content_seen", False):
            self._close_think_line()
            if not self.head_printed:
                self.head_printed = True
                self.append("助手\n", "role_agent")
            self.append(text + "\n", "body")
            self._stream_content_seen = True

    def _begin_stream(self):
        """记录本轮输出的起点，便于识别出误输出的工具 JSON 后回滚。"""
        self._flush_pending()
        self.stream_start = self.chat.index("end-1c")
        self.head_printed = False
        self._stream_content_seen = False
        self._think_begin()

    def _drop_streamed(self, keep_text):
        """模型把工具调用当正文打印时，删掉这段 JSON 再继续。"""
        self._flush_pending()
        self._think_active = False
        self._think_tick_id += 1
        self._think_hdr = None
        self._think_t0 = None
        self._think_mark_set("end-1c", "left")
        try:
            if self.stream_start:
                self.chat.configure(state="normal")
                self.chat.delete(self.stream_start, "end-1c")
                self.chat.configure(state="disabled")
        except Exception:
            pass
        self.stream_start = None
        self.head_printed = False
        self._md_block_start = None
        if keep_text.strip():
            self.head_printed = True
            self.append("助手\n", "role_agent")
            self.append(keep_text.strip() + "\n", "body")

    def _show_placeholder(self):
        if self.input.get("1.0", "end").strip():
            return
        self._ph_on = True
        self.input.configure(fg="#86868b")
        self.input.insert("1.0", self._ph_text)
        self.input.tag_add("ph", "1.0", "end-1c")

    def _hide_placeholder(self):
        if not getattr(self, "_ph_on", False):
            return False
        self.input.delete("1.0", "end")
        self.input.configure(fg=C.TEXT)
        self._ph_on = False
        return True

    def _on_input_focus(self, event=None):
        try:
            self.input.master.configure(highlightbackground=C.ACCENT)
        except Exception:
            pass
        if self._hide_placeholder():
            self.input.mark_set("insert", "1.0")

    def _on_input_blur(self, event=None):
        try:
            self.input.master.configure(highlightbackground=C.BORDER)
        except Exception:
            pass
        if not self.input.get("1.0", "end").strip():
            self._show_placeholder()

    def _on_return(self, event):
        if event.state & 0x0001:  # Shift
            return None
        try:
            if self._slash_visible():
                self._slash_accept()
                return "break"
        except Exception:
            pass
        self.send()
        return "break"

    def _on_auto_toggle(self):
        GATE.auto_all = self.auto_var.get()
        if GATE.auto_all:
            self.status_var.set("已开启自动批准：所有工具操作不再弹窗")
        self._sync_mode_label()

    def _on_shell_toggle(self):
        state = "开启" if self.shell_var.get() else "关闭"
        self.status_var.set("命令执行工具已%s" % state)
        self._sync_mode_label()

    def _on_plan_toggle(self):
        if self.plan_var.get():
            self.status_var.set("计划模式：只输出步骤，不执行任何工具")
        else:
            self.status_var.set("执行模式：可以调用工具")
        self._sync_mode_label()

    # ---------------- 硬件监控

    def _start_monitor(self):
        threading.Thread(target=self._monitor_loop, daemon=True).start()

    def _monitor_loop(self):
        while not self.monitor_stop:
            try:
                info = self.monitor.sample()
                self.post(self._update_monitor, info)
            except Exception:
                pass
            for _ in range(20):
                if self.monitor_stop:
                    return
                time.sleep(0.1)

    def _update_monitor(self, info):
        self.sysinfo = info
        cpu = info.get("cpu") or 0.0
        ram_pct = info.get("ram_pct") or 0.0

        self.hw_widgets["cpu"]["pct"] = cpu
        self.hw_widgets["cpu"]["var"].set("%.0f%%" % cpu)

        self.hw_widgets["ram"]["pct"] = ram_pct
        self.hw_widgets["ram"]["var"].set("%.1f / %.1f G" % (
            info.get("ram_used", 0), info.get("ram_total", 0)))

        if info.get("gpu") is None:
            self.hw_widgets["gpu"]["pct"] = 0.0
            self.hw_widgets["gpu"]["var"].set("无独显")
        else:
            self.hw_widgets["gpu"]["pct"] = info["gpu"]
            self.hw_widgets["gpu"]["var"].set("%.0f%%  %.1f/%.1fG" % (
                info["gpu"], info.get("vram_used") or 0, info.get("vram_total") or 0))

        for key in self.hw_widgets:
            self._draw_bar(key)

        note = []
        if info.get("gpu_name"):
            note.append(info["gpu_name"])
        if info.get("gpu_temp") is not None:
            note.append("%d°C" % info["gpu_temp"])
        if not info.get("gpu_name") and psutil is None:
            note.append("未安装 psutil，读不到 CPU/内存")
        if not info.get("gpu_name") and psutil is not None:
            note.append("未检测到 NVIDIA 显卡")
        self.hw_note.set(" · ".join(note) if note else "")

    def _draw_bar(self, key):
        item = self.hw_widgets[key]
        canvas = item["bar"]
        canvas.delete("all")
        width = canvas.winfo_width()
        height = canvas.winfo_height()
        if width <= 2:
            return
        canvas.create_rectangle(0, 0, width, height, fill=C.PANEL2, outline="")
        fill_w = int(width * max(0.0, min(100.0, item["pct"])) / 100.0)
        if fill_w > 0:
            canvas.create_rectangle(0, 0, fill_w, height, fill=item["color"], outline="")

    # ---------------- 项目目录

    def _refresh_project_label(self):
        def short(p):
            p = str(p or "")
            return p if len(p) <= 34 else ("…" + p[-33:])
        if PROJECT_DIR:
            self.project_var.set("项目：%s" % short(PROJECT_DIR))
        else:
            self.project_var.set("项目：未选择（相对路径按程序目录解析）")

    def choose_project(self):
        from tkinter import filedialog

        path = filedialog.askdirectory(title="选择代码项目目录")
        if not path:
            return
        global PROJECT_DIR
        PROJECT_DIR = os.path.normpath(path)
        cfg = load_config()
        cfg["project_dir"] = PROJECT_DIR
        save_config(cfg)
        self._refresh_project_label()
        self._refresh_file_tree()
        self.status_var.set("项目目录已切换：%s" % PROJECT_DIR)

    def session_set_project(self, path):
        """工具线程里改了项目目录后回到主线程更新界面与会话。"""
        self.session_project = path or ""
        try:
            self._refresh_project_label()
            self._refresh_file_tree()
        except Exception:
            pass

    def open_project_in_vscode(self):
        if not PROJECT_DIR:
            self.choose_project()
            if not PROJECT_DIR:
                return
        code = find_vscode()
        if not code:
            self.status_var.set("没找到 VS Code 的 code 命令")
            return
        flags = 0x08000000 if os.name == "nt" else 0
        subprocess.Popen('"%s" "%s"' % (code, PROJECT_DIR), shell=True,
                         creationflags=flags)
        self.status_var.set("已在 VS Code 打开项目")

    def clear_chat(self):
        if self.busy:                      # 正在生成就先生成停下，否则它还会继续写
            self.stop_generation()
        self.chat.configure(state="normal")
        self.chat.delete("1.0", "end")
        self.chat.configure(state="disabled")
        self.history = [{"role": "system", "content": SYSTEM_PROMPT}]
        self.totals = self._new_totals()
        self._ctx_used = 0
        for key, var in self.stat_vars.items():
            var.set("0" if key in ("turns", "in", "out", "total_tok") else "-")
        self._refresh_conv_card()
        self._save_session()
        self._render_memory()
        self.status_var.set("已清空本对话的聊天记录（记忆仍保留，可点「清空记忆」）")

    def _chatlog_path(self):
        d = self._chatlog_root()
        if not d:
            return ""
        return os.path.join(d, _safe_folder_name(self.session_name or "对话") + ".md")

    def _append_chatlog(self, user_text, model, start):
        """把这一轮的用户话和回答追加到 记录目录\\对话名.md。"""
        path = self._chatlog_path()
        if not path:
            return
        answers = []
        try:
            for m in self.history[max(0, start):]:
                if m.get("role") == "assistant":
                    c = (m.get("content") or "").strip()
                    if c:
                        answers.append(c)
        except Exception:
            pass
        if not (user_text or answers):
            return

        def clean(t):
            return str(t).replace("\r", "").replace("\n", "  \n")

        lines = ["", "## %s · %s" % (datetime.now().strftime("%Y-%m-%d %H:%M"),
                                     model or "")]
        if user_text:
            lines.append("**我**：%s" % clean(user_text))
        for a in answers:
            lines.append("**助手**：%s" % clean(a))
        try:
            new = not os.path.exists(path)
            with open(path, "a", encoding="utf-8", newline="") as f:
                if new:
                    f.write("# 对话记录 · %s\n\n" % (self.session_name or "对话"))
                    f.write("> 每轮自动追加，一个对话项目一个文件；"
                            "可以直接编辑或删除。\n")
                f.write("\n\n".join(lines) + "\n")
        except Exception:
            pass

    def _set_busy(self, busy):
        self.busy = busy
        if not busy:
            self._think_active = False
        try:
            if hasattr(self.send_btn, "set_alt"):
                self.send_btn.set_alt(busy)
                self.send_btn.set_enabled(True)
            elif hasattr(self.send_btn, "set_enabled"):
                self.send_btn.set_enabled(not busy)
            else:
                self.send_btn.configure(state="disabled" if busy else "normal")
        except Exception:
            pass
        self.status_var.set("正在生成…（点 ■ 或按 Esc 停止）" if busy else "就绪")

    def _begin_turn(self):
        """开始新一轮生成：换一个新的停止事件，并让旧线程的收尾失效。"""
        self._turn_id += 1
        self.stop_evt = threading.Event()
        return self._turn_id, self.stop_evt

    def stop_generation(self):
        """停掉当前这一轮生成：立刻恢复界面，后台线程自行退出。"""
        if not self.busy:
            return
        self.stop_evt.set()
        self._think_active = False
        self._think_tick_id += 1
        try:
            self.client.abort()
        except Exception:
            pass
        with self._buf_lock:
            self.token_buf.clear()
            self.think_buf.clear()
        # 把「思考中」定格成「已停止」，不让计时继续走
        try:
            if getattr(self, "_think_t0", None):
                elapsed = max(0.0, time.time() - self._think_t0)
                self._set_think_header("已停止 · 用时 %.1fs" % elapsed)
                self._think_t0 = None
        except Exception:
            pass
        try:
            self._close_think_line()
        except Exception:
            pass
        try:
            self.append("（已停止生成）\n", "hint")
        except Exception:
            pass
        self._set_busy(False)
        try:
            self.status_var.set("已停止生成，可以继续输入")
        except Exception:
            pass

    # ---------------- 模型

    def refresh_models(self):
        def work():
            try:
                models = self.client.list_models()
            except Exception as exc:
                msg = ("[错误] 无法连接 Ollama（%s）。\n请确认 Ollama 已启动：%s\n"
                       % (exc, OLLAMA_BASE))
                self.post(self.ollama_var.set, "Ollama：连接失败")
                self.post(self.append, msg, "err")
                return
            self.post(self._apply_models, models)

        self.ollama_var.set("Ollama：检测中…")
        threading.Thread(target=work, daemon=True).start()

    def _rebuild_model_menu(self):
        try:
            self.model_menu.delete(0, "end")
            cur = self.model_var.get() or DEFAULT_CHAT_MODEL
            for name in self.model_values:
                self.model_menu.add_radiobutton(
                    label=("● " if name == cur else "    ") + name,
                    command=lambda n=name: self._pick_model(n))
            self.model_btn.configure(text="%s ▾" % cur)
        except Exception:
            pass

    def _pick_model(self, name):
        self.model_var.set(name)
        self._rebuild_model_menu()
        self._refresh_ctx(name)
        try:
            cfg = load_config()
            cfg["last_model"] = name
            save_config(cfg)
        except Exception:
            pass

    @staticmethod
    def _fmt_ctx(n):
        try:
            n = int(n)
        except Exception:
            return ""
        if n >= 1024:
            k = n / 1024.0
            return ("%dk" % round(k)) if k >= 10 else ("%.1fk" % k)
        return str(n)

    def _rebuild_ctx_menu(self):
        m = getattr(self, "ctx_menu", None)
        if m is None:
            return
        try:
            m.delete(0, "end")
            tick = "✓ "
            auto = NUM_CTX_PREF == 0
            m.add_command(label=(tick if auto else "   ") + "自动（按显存）",
                          command=lambda: self.set_ctx_pref(0))
            m.add_separator()
            for label, val in CTX_CHOICES[1:]:
                on = int(NUM_CTX_PREF) == int(val)
                m.add_command(label=(tick if on else "   ") + "固定 %s" % label,
                              command=lambda v=val: self.set_ctx_pref(v))
            m.add_separator()
            m.add_command(label="当前生效：%s" % (self.ctx_var.get() or "查询中"),
                          state="disabled")
        except Exception:
            pass

    def set_ctx_pref(self, value):
        """在输入栏里直接改上下文上限，写配置并立刻按新值刷新显示。"""
        global NUM_CTX_PREF
        try:
            NUM_CTX_PREF = int(value or 0)
        except Exception:
            NUM_CTX_PREF = 0
        try:
            cfg = load_config()
            cfg["num_ctx"] = NUM_CTX_PREF
            save_config(cfg)
        except Exception:
            pass
        self.status_var.set("上下文：%s" % ctx_label(NUM_CTX_PREF))
        try:
            self.ctx_menu_btn.configure(
                text="上下文 %s ▾" % ctx_label(NUM_CTX_PREF)
                if NUM_CTX_PREF else "上下文 ▾")
        except Exception:
            pass
        self._refresh_ctx(self.model_var.get())

    def _set_ctx_text(self, n):
        self.ctx_var.set(("%s 上下文" % self._fmt_ctx(n)) if n else "")
        try:
            if NUM_CTX_PREF:
                self.ctx_menu_btn.configure(
                    text="上下文 %s ▾" % (self._fmt_ctx(n)
                                         or ctx_label(NUM_CTX_PREF)))
            else:
                self.ctx_menu_btn.configure(
                    text="上下文 %s ▾" % self._fmt_ctx(n) if n
                    else "上下文 ▾")
        except Exception:
            pass
        try:
            self._refresh_conv_card()
        except Exception:
            pass

    def _num_ctx(self, model):
        """本次请求实际用的上下文（按显存卡住，避免溢出到内存）。"""
        mx = None
        try:
            mx = self._ctx_cache.get(model)
        except Exception:
            pass
        size = 0.0
        try:
            size = self.client.model_size(model)
        except Exception:
            pass
        return auto_num_ctx(mx, size)

    def _refresh_ctx(self, model=None):
        model = model or self.model_var.get()
        if not model:
            return
        if model in self._ctx_cache:
            self._set_ctx_text(auto_num_ctx(self._ctx_cache[model],
                                            self._ctx_size.get(model, 0)))
            return
        self.ctx_var.set("上下文…")

        def work():
            n = self.client.context_length(model)
            size = self.client.model_size(model)
            self._ctx_cache[model] = n
            self._ctx_size[model] = size
            self.post(lambda: self._set_ctx_text(auto_num_ctx(n, size))
                      if self.model_var.get() == model else None)

        threading.Thread(target=work, daemon=True).start()

    def _cycle_model(self, step):
        values = list(getattr(self, "model_values", []) or [])
        if not values:
            return
        try:
            i = values.index(self.model_var.get())
        except ValueError:
            i = 0
        self._pick_model(values[(i + step) % len(values)])

    def _apply_models(self, models):
        # 嵌入模型（nomic-embed 之类）不能聊天，不放进选择列表
        models = [m for m in (models or []) if "embed" not in m.lower()]
        if not models:
            self.ollama_var.set("Ollama：已连接，但没有可聊天的模型")
            return
        self.ollama_var.set("Ollama：已连接 · %d 个模型" % len(models))
        self.model_values = list(models)
        current = self.model_var.get()
        saved = ""
        try:
            saved = str((self.cfg or {}).get("last_model") or "")
        except Exception:
            saved = ""
        first = not getattr(self, "_models_applied", False)
        if first and saved in models:
            current = saved
        if current not in models:
            preferred = next((m for m in models if "coder" in m), models[0])
            current = preferred
        self.model_var.set(current)
        self._models_applied = True
        self._rebuild_model_menu()
        self._refresh_ctx()

    def pick_vl_model(self):
        values = list(getattr(self, "model_values", []) or [])
        for m in values:
            low = m.lower()
            if "vl" in low or "vision" in low or "llava" in low:
                return m
        return ""

    # ---------------- 发送 & 智能体循环

    @staticmethod
    def _call_key(name, args):
        """web_search / web_fetch 忽略可选的条数参数，避免同义重复。"""
        if name == "web_search":
            return (name, str(args.get("query", "")).strip())
        if name == "web_fetch":
            return (name, str(args.get("url", "")).strip())
        return (name, json.dumps(args, ensure_ascii=False, sort_keys=True,
                                 default=str))

    @staticmethod
    def _brief_result(result):
        """对话区只展示结果摘要，完整结果仍然回传给模型。"""
        text = (result or "").strip()
        if len(text) <= 320:
            return text
        lines = text.splitlines()
        n = text.count("标题：")
        if n >= 2:
            head = lines[0]
            if "条结果" in head:
                return head + "（摘要已交给模型）"
            return "%s（共 %d 条结果，完整内容已交给模型）" % (head, n)
        if len(lines) > 5:
            return "\n".join(lines[:4]) + "\n…（共 %d 行）" % len(lines)
        return text[:320] + "…"

    def _answer_from_results(self, model, messages, stop=None, tid=None):
        """模型拿到结果还反复调工具时，强制它只根据结果作答。"""
        stop = stop or self.stop_evt

        def on_tok(piece):
            if self._turn_id == tid and not stop.is_set():
                self.push_token(piece)

        def on_thk(piece):
            if self._turn_id == tid and not stop.is_set():
                self.push_think(piece)

        def post_ui(fn, *args):
            def run():
                if stop.is_set():
                    return
                if tid is not None and self._turn_id != tid:
                    return
                fn(*args)
            self.post(run)

        try:
            if stop.is_set():
                return
            post_ui(self._begin_stream)
            follow = list(messages) + [{
                "role": "user",
                "content": "不要调用任何工具。请只根据上面拿到的工具结果，"
                           "用简洁的中文直接回答用户的问题；有链接和摘要就概括要点。"}]
            msg, metrics = self.client.chat(model, follow, None,
                                            on_token=on_tok,
                                            on_think=on_thk,
                                            stop=stop)
            if stop.is_set():
                return
            raw = (msg.get("content") or "").strip()
            post_ui(self._ensure_content, raw)
            post_ui(self._format_md_block, raw)
            self.record(metrics, "", model)
            post_ui(self._show_metrics, metrics)
            if raw:
                self.history.append({"role": "assistant", "content": raw})
        except Exception as exc:
            if not stop.is_set():
                post_ui(self.append, "[错误] %s\n" % exc, "err")

    def send(self):
        if self.busy:
            return
        if getattr(self, "_ph_on", False):
            self._hide_placeholder()
            self.input.focus_set()
            return
        text = self.input.get("1.0", "end").strip()
        if not text:
            return
        if text.startswith("/"):
            self._slash_hide()
            self.input.delete("1.0", "end")
            self.input.configure(fg=C.TEXT)
            self._drafts.pop(self.session_id, None)
            self._handle_slash(text)
            return
        self.input.delete("1.0", "end")
        self.input.configure(fg=C.TEXT)
        self._drafts.pop(self.session_id, None)

        self.append("你\n", "role_user")
        self.append(text + "\n", "body")
        try:
            self.chat.see("end")
        except Exception:
            pass
        self.history.append({"role": "user", "content": text})
        self._turn_log_start = len(self.history) - 1
        self._maybe_autoname(text)

        tid, evt = self._begin_turn()
        self._set_busy(True)
        opts = (self.model_var.get().strip() or DEFAULT_CHAT_MODEL,
                bool(self.plan_var.get()),
                bool(self.shell_var.get()))
        self.memory_model = opts[0]

        target = parse_target_chars(text)
        if target and not opts[1]:          # 计划模式只出方案，不自动写长文
            threading.Thread(target=self._long_turn,
                             args=(text, opts, target, tid, evt),
                             daemon=True).start()
            return
        threading.Thread(target=self._agent_turn,
                         args=(text, opts, tid, evt), daemon=True).start()

    # ---------------- 长文模式：大纲 → 分段生成 → 合并成文档

    def _plan_long(self, user_text, target, model, stop=None):
        stop = stop or self.stop_evt
        n = max(2, min(10, int(round(target / 900.0)) or 2))
        prompt = ("任务：%s\n目标字数：约 %d 字，分成 %d 段左右，每段 800~1200 字。\n"
                  "只输出 JSON，格式："
                  '{"title":"文章标题","sections":[{"heading":"小标题","brief":"这段写什么"}]}'
                  % (user_text, target, n))
        msgs = [{"role": "system",
                 "content": "你是写作规划助手，只输出一个 JSON 对象，不要解释。"},
                {"role": "user", "content": prompt}]
        try:
            msg, metrics = self.client.chat(
                model, msgs, tools=None, num_ctx=min(self._num_ctx(model), 8192),
                stop=stop, timeout=180)
            self.record(metrics, user_text, model)
            obj = _json_object(msg.get("content") or "")
        except Exception:
            obj = None
        secs = []
        title = ""
        if obj:
            title = str(obj.get("title") or "").strip()
            for s in (obj.get("sections") or [])[:12]:
                if isinstance(s, dict):
                    h = str(s.get("heading") or "").strip()
                    b = str(s.get("brief") or "").strip()
                    if h:
                        secs.append({"heading": h, "brief": b})
        if not secs:
            title = title or (re.sub(r"^(帮我|请|写一篇|写个|写)", "", user_text).strip()[:14]
                              or "长文")
            secs = [{"heading": "第 %d 部分" % i,
                     "brief": "承接上文，围绕主题继续展开"} for i in range(1, n + 1)]
        for s in secs:
            s["_title"] = title or "长文"
        return secs

    def _write_section(self, user_text, secs, idx, prev_tail, model, stop=None):
        stop = stop or self.stop_evt
        cur = secs[idx - 1]
        outline = "\n".join("%d. %s" % (i + 1, s["heading"])
                            for i, s in enumerate(secs))
        per = 1000
        prompt = ("全文要求：%s\n\n文章结构：\n%s\n\n"
                  "现在只写第 %d 段「%s」，要点：%s。\n"
                  "%s"
                  "要求：直接输出这一段正文，不要重复小标题、不要解释、不要写其它段，"
                  "本段写满约 %d 字（不少于 %d 字）再收尾。" % (
                      user_text, outline, idx, cur["heading"],
                      cur["brief"] or "围绕主题展开",
                      ("上一段结尾（不要重复）：%s\n" % prev_tail) if prev_tail else "",
                      per, int(per * 0.8)))
        msgs = [{"role": "system",
                 "content": "你是中文写作助手，文笔流畅，只输出正文。"},
                {"role": "user", "content": prompt}]
        msg, metrics = self.client.chat(model, msgs, tools=None,
                                        num_ctx=self._num_ctx(model),
                                        stop=stop, timeout=600)
        self.record(metrics, user_text, model)
        return (msg.get("content") or "").strip()

    def _long_turn(self, user_text, opts, target, tid=None, evt=None):
        model = opts[0]
        if tid is None:
            tid = self._turn_id
        if evt is None:
            evt = self.stop_evt

        def cur():
            return self._turn_id == tid and not evt.is_set()

        try:
            if not cur():
                return
            self.post(self.append,
                      "长文模式：目标 %d 字，先出大纲，再分段生成，最后合并成一份文档。\n"
                      % target, "hint")
            secs = self._plan_long(user_text, target, model, stop=evt)
            if not cur():
                return
            title = secs[0].get("_title") or "长文"
            self.post(self.append,
                      "大纲（%d 段）：%s\n" % (len(secs),
                                             " / ".join(s["heading"] for s in secs)),
                      "body")

            base = (_output_root() or PROJECT_DIR
                    or os.path.join(os.path.expanduser("~"), "Desktop"))
            outdir = os.path.join(base, _safe_folder_name(title))
            try:
                os.makedirs(outdir, exist_ok=True)
            except Exception:
                outdir = base

            parts, prev_tail = [], ""
            for i, sec in enumerate(secs, 1):
                if not cur():
                    break
                self.post(self.append, "→ 第 %d/%d 段：%s\n"
                          % (i, len(secs), sec["heading"]), "tool")
                try:
                    body = self._write_section(user_text, secs, i, prev_tail,
                                               model, stop=evt)
                except Exception as exc:
                    if cur():
                        self.post(self.append, "  第 %d 段失败：%s\n" % (i, exc), "err")
                    continue
                if not cur():
                    break
                if not body:
                    continue
                parts.append((sec["heading"], body))
                prev_tail = body[-200:]
                try:
                    fn = os.path.join(outdir, "%02d_%s.md"
                                      % (i, _safe_folder_name(sec["heading"])))
                    with open(fn, "w", encoding="utf-8", newline="") as f:
                        f.write("## %s\n\n%s\n" % (sec["heading"], body))
                except Exception:
                    pass
                self.post(self.append, "  ✓ %d 字\n" % len(body), "tool_res")

            if not cur():
                return
            if not parts:
                self.post(self.append, "没有生成任何内容。\n", "err")
                return
            content = "\n\n".join("## %s\n\n%s" % (h, b) for h, b in parts)
            try:
                res = t_new_document(title, content, app="WPS")
            except Exception as exc:
                res = "合并保存失败：%s" % exc
            self.post(self.append, "\n分段文件：%s\n%s\n" % (outdir, res), "tool_res")
            self.history.append({
                "role": "assistant",
                "content": "已生成《%s》，共 %d 段、%d 字。\n分段原稿在 %s\n%s"
                           % (title, len(parts), len(content), outdir, res)})
        except Exception as exc:
            if cur():
                self.post(self.append, "[错误] 长文生成失败：%s\n" % exc, "err")
        finally:
            if self._turn_id == tid:
                self.post(self._save_session)
                self.post(self._render_memory)
                try:
                    self._append_chatlog(user_text, model,
                                         getattr(self, "_turn_log_start", 0))
                except Exception:
                    pass
                self.post(self._set_busy, False)

    def _agent_turn(self, user_text, opts=None, tid=None, evt=None):
        if opts is None:  # 兜底：没传就自己读（需在主线程上下文）
            opts = (self.model_var.get().strip() or DEFAULT_CHAT_MODEL,
                    bool(self.plan_var.get()), bool(self.shell_var.get()))
        if tid is None:
            tid = self._turn_id
        if evt is None:
            evt = self.stop_evt
        model, plan_mode, shell_enabled = opts

        def cur():
            return self._turn_id == tid and not evt.is_set()

        def on_tok(piece):
            if self._turn_id == tid and not evt.is_set():
                self.push_token(piece)

        def on_thk(piece):
            if self._turn_id == tid and not evt.is_set():
                self.push_think(piece)

        def post_ui(fn, *args):
            def run():
                if self._turn_id == tid and not evt.is_set():
                    fn(*args)
            self.post(run)

        stopped = False
        try:
            specs = [] if plan_mode else tool_specs(shell_enabled)
            base_prompt = self._system_prompt()
            if plan_mode:
                base_prompt += ("\n\n【计划模式】这次只输出可执行的步骤计划"
                                "（改哪些文件、做什么改动），不要调用任何工具。")
            kb_block, kb_src = self._kb_context(user_text)
            if kb_block:
                base_prompt += kb_block
                post_ui(self.append,
                          "（知识库：参考 %s）\n" % "、".join(kb_src[:3]), "hint")
            messages = [{"role": "system", "content": base_prompt}]
            messages += [m for m in self.history if m.get("role") != "system"]
            step_failed = False
            nudges = 0
            abort_turn = False
            last_ok = ""
            last_tool = ""
            self._turn_seen = {}
            for _step in range(MAX_STEPS):
                if not cur():
                    stopped = True
                    break
                with self._buf_lock:
                    self.token_buf.clear()
                post_ui(self._begin_stream)

                msg, metrics = self.client.chat(model, messages, specs,
                                                on_token=on_tok,
                                                on_think=on_thk,
                                                num_ctx=self._num_ctx(model),
                                                stop=evt)

                if evt.is_set():
                    # 用户已点停止：界面在 stop_generation() 里已经收尾，
                    # 这里只把已经流出来的半截回答补进历史，不再碰界面。
                    stopped = True
                    part = (msg.get("content") or "").strip()
                    if part and self._turn_id == tid:
                        self.history.append({"role": "assistant", "content": part})
                    break
                if self._turn_id != tid:
                    return

                raw = msg.get("content") or ""
                native = msg.get("tool_calls") or []
                if native:
                    calls, shown = native, raw
                    post_ui(self._ensure_content, raw)
                else:
                    calls, shown = extract_text_tool_calls(raw)
                    if calls:
                        post_ui(self._drop_streamed, shown)
                    else:
                        post_ui(self._ensure_content, raw)

                self.record(metrics, user_text, model)
                post_ui(self._format_md_block,
                          shown if (calls and not native) else raw)

                if calls:
                    post_ui(self._mark_head)
                    amsg = (sanitize_assistant(msg) if native
                            else {"role": "assistant", "content": raw})
                    self.history.append(amsg)
                    messages.append(amsg)      # 关键：本轮内也要让模型看到自己刚发的调用
                    step_failed = False
                    for tc in calls:
                        if not cur():
                            stopped = True
                            break
                        fn = tc.get("function") or {}
                        name = fn.get("name") or ""
                        args = parse_args(fn.get("arguments"))
                        call_key = self._call_key(name, args)
                        last_tool = name
                        seen_n = self._turn_seen.get(call_key, 0)
                        self._turn_seen[call_key] = seen_n + 1
                        if seen_n > 0 and last_ok:
                            # 已经成功过还重发同一个调用：不再打扰用户，直接收尾
                            abort_turn = True
                            continue
                        post_ui(self._close_think_line)
                        post_ui(self._think_finish)
                        post_ui(self.append,
                                  "⚙ %s %s\n" % (name, self._fmt_args(args)),
                                  "tool")
                        if seen_n == 0:
                            result = call_tool(name, args)
                            if not any(k in result for k in
                                       ("失败", "错误", "不存在", "error:")):
                                last_ok = name + "：" + result.split("\n")[0]
                        else:
                            result = ("（这个调用本轮已经做过，结果不会变。"
                                      "请换个做法：文件已存在就用 edit_file，"
                                      "写完代码就用 compile_check。）")
                            abort_turn = True
                        if not cur():
                            stopped = True
                            break
                        bad = any(k in result for k in
                                  ("失败", "错误", "不存在", "error:"))
                        if bad:
                            step_failed = True
                        if bad:
                            post_ui(self.append,
                                    "  ✗ %s\n" % self._brief_result(result),
                                    "tool_bad")
                        else:
                            post_ui(self.append,
                                    "  ✓ %s\n" % self._brief_result(result),
                                    "tool_ok")
                        if native:
                            tmsg = {"role": "tool", "tool_name": name,
                                    "content": result}
                        else:
                            # 不支持原生工具调用的模型，用普通消息回传结果更容易理解
                            tmsg = {"role": "user",
                                    "content": "【工具 %s 返回】\n%s\n\n"
                                               "（信息足够就直接回答用户，不要再调用工具。）"
                                               % (name, result)}
                        self.history.append(tmsg)
                        messages.append(tmsg)
                    if stopped:
                        break
                    post_ui(self._show_metrics, metrics)
                    if abort_turn:
                        if last_tool in INFO_TOOLS and last_ok and not plan_mode:
                            post_ui(self.append,
                                      "（模型想重复调用，已拦下，用现有结果直接回答）\n",
                                      "hint")
                            self._answer_from_results(model, messages, stop=evt, tid=tid)
                        elif last_ok:
                            post_ui(self.append, "已完成：%s\n" % last_ok, "hint")
                        else:
                            post_ui(self.append,
                                      "（模型在重复同一步，本轮先停下，避免白白耗时间）\n",
                                      "hint")
                        break
                    continue

                post_ui(self._show_metrics, metrics)
                self.history.append(sanitize_assistant(msg))
                if not shown.strip():
                    # 有些模型（qwen3.5:9b 偶发）把收尾话写进 thinking，正文为空：
                    # 先要把「思考中」定格，避免一直转；工具已成功就不再报错打扰用户。
                    post_ui(self._close_think_line)
                    post_ui(self._think_finish)
                    if not last_ok and not getattr(self, "_think_has_text", False):
                        post_ui(self.append, "（模型没有返回内容）\n", "hint")
                if step_failed and nudges < 2 and not plan_mode:
                    nudges += 1
                    step_failed = False
                    post_ui(self.append, "（工具报错了，自动要求模型继续修复）\n", "hint")
                    self.history.append({
                        "role": "user",
                        "content": "刚才工具返回了错误，请直接调用工具把问题修好，"
                                   "不要只做解释。"})
                    continue
                break
            else:
                if cur():
                    if last_tool in INFO_TOOLS and last_ok and not plan_mode:
                        post_ui(self.append,
                                  "（到工具调用上限，用已经拿到的结果直接回答）\n", "hint")
                        self._answer_from_results(model, messages, stop=evt, tid=tid)
                    else:
                        post_ui(self.append,
                                  "[提示] 已达到 %d 轮工具调用上限，本轮停止。\n" % MAX_STEPS,
                                  "err")

        except Exception as exc:
            if cur():
                detail = str(exc)
                post_ui(self.append, "[错误] %s\n" % detail, "err")
        finally:
            if self._turn_id == tid:
                if not stopped:
                    self._trim_history()
                    self.post(self._save_session)
                    self.post(self._render_memory)
                    try:
                        self._append_chatlog(user_text, model,
                                             getattr(self, "_turn_log_start", 0))
                    except Exception:
                        pass
                    self.post(self._set_busy, False)
                    if (self.auto_summary_enabled
                            and len(self.history) - 1 >= COMPRESS_TRIGGER):
                        threading.Thread(target=self._compress_context,
                                         daemon=True).start()
                else:
                    self.post(self._save_session)

    def _mark_head(self):
        self._flush_pending()
        if not self.head_printed:
            self.head_printed = True
            self.append("助手\n", "role_agent")

    def _show_metrics(self, metrics):
        self._flush_pending()
        try:
            if self.chat.get("end-2c", "end-1c") not in ("\n", ""):
                self.append("\n", "body")
        except Exception:
            pass
        line = ("  输入 %s tok · 输出 %s tok · 预填充 %.1f t/s · 生成 %.1f t/s · 耗时 %.2fs\n"
                % ("{:,}".format(metrics["prompt_tokens"]),
                   "{:,}".format(metrics["output_tokens"]),
                   metrics["prefill_tps"], metrics["decode_tps"], metrics["total_sec"]))
        self.append(line, "metric")
        self.update_metrics_ui(metrics)

    def _trim_history(self):
        if len(self.history) <= HISTORY_LIMIT:
            return
        head = self.history[:1]
        tail = self.history[-(HISTORY_LIMIT - 1):]
        while tail and tail[0].get("role") == "tool":
            tail.pop(0)
        self.history = head + tail

    def run(self):
        self.root.mainloop()


# ---------------------------------------------------------------- 自检

def selftest():
    lines = []
    ok = True
    checks = [
        ("requests", lambda: __import__("requests")),
        ("pyautogui", lambda: __import__("pyautogui")),
        ("PIL", lambda: __import__("PIL")),
        ("tkinter", lambda: __import__("tkinter")),
        ("ddgs", lambda: __import__("ddgs")),
        ("pypdf", lambda: __import__("pypdf")),
    ]
    for name, fn in checks:
        try:
            fn()
            lines.append("[OK]   %s" % name)
        except Exception as exc:
            ok = False
            lines.append("[FAIL] %s -> %s" % (name, exc))
    try:
        r = requests.get(OLLAMA_BASE + "/api/tags", timeout=5)
        lines.append("[OK]   ollama %s models=%s" % (r.status_code, len(r.json().get("models", []))))
    except Exception as exc:
        lines.append("[WARN] ollama 未连接 -> %s" % exc)
    path = os.path.join(BASE_DIR, "selftest_result.txt")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    return 0 if ok else 1


def enable_dpi_awareness():
    """让 Windows 按物理像素渲染，避免高分屏下界面发虚。"""
    import ctypes
    # 先试 per-monitor（2），再试 system（1），最后退回旧 API
    for func, arg in ((getattr(ctypes.windll.shcore, "SetProcessDpiAwareness", None), 2),
                      (getattr(ctypes.windll.shcore, "SetProcessDpiAwareness", None), 1),
                      (getattr(ctypes.windll.user32, "SetProcessDPIAware", None), None)):
        if func is None:
            continue
        try:
            if arg is None:
                func()
            else:
                func(arg)
            return
        except Exception:
            continue


def dpi_report():
    """诊断用：把 DPI 相关状态写进 diag.txt。"""
    import ctypes
    lines = []
    try:
        root = __import__("tkinter").Tk()
        root.withdraw()
        lines.append("tk scale px/inch = %.2f" % root.winfo_fpixels("1i"))
        lines.append("tk screen = %dx%d" % (root.winfo_screenwidth(), root.winfo_screenheight()))
        root.destroy()
    except Exception as exc:
        lines.append("tk error %s" % exc)
    try:
        lines.append("GetDpiForSystem = %d" % ctypes.windll.user32.GetDpiForSystem())
    except Exception as exc:
        lines.append("dpi sys err %s" % exc)
    try:
        hdc = ctypes.windll.user32.GetDC(0)
        lines.append("LOGPIXELSX = %d" % ctypes.windll.gdi32.GetDeviceCaps(hdc, 88))
        ctypes.windll.user32.ReleaseDC(0, hdc)
    except Exception as exc:
        lines.append("gdi err %s" % exc)
    lines.append("SM_CXSCREEN = %d" % ctypes.windll.user32.GetSystemMetrics(0))
    try:
        app = App()
        app.root.update()
        lines.append("app scale=%.3f geom=%s w=%d h=%d" % (
            app.scale, app.root.geometry(),
            app.root.winfo_width(), app.root.winfo_height()))
        app.monitor_stop = True
        app.root.destroy()
    except Exception as exc:
        lines.append("app err %s" % exc)
    with open(os.path.join(BASE_DIR, "diag.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def enable_dark_titlebar(root):
    """Windows 10/11 浅色标题栏，与 Apple 风格的白色界面统一。"""
    try:
        import ctypes
        root.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(root.winfo_id())
        value = ctypes.c_int(0)
        for attr in (20, 19):
            ctypes.windll.dwmapi.DwmSetWindowAttribute(
                hwnd, attr, ctypes.byref(value), ctypes.sizeof(value))
    except Exception:
        pass


def main():
    if "--selftest" in sys.argv:
        sys.exit(selftest())
    enable_dpi_awareness()
    if "--diag" in sys.argv:
        dpi_report()
        return
    if "--demo" in sys.argv:
        app = App()
        GATE.auto_all = True
        app.root.after(1200, lambda: (app.input.insert(
            "1.0", "新建 demo.c，输出 hello world，写完用 compile_check 检查"), app.send()))
        app.run()
        return
    try:
        while True:
            app = App()
            app._relaunch = False
            app.run()
            if not getattr(app, "_relaunch", False):
                break
    except Exception:
        err = traceback.format_exc()
        try:
            with open(os.path.join(BASE_DIR, "crash.log"), "a", encoding="utf-8") as f:
                f.write("\n" + datetime.now().strftime("%Y-%m-%d %H:%M:%S") + "\n" + err + "\n")
        except Exception:
            pass
        raise


if __name__ == "__main__":
    main()

