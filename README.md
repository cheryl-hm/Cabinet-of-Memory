# The Cabinet of Memory · 档案信息识别与结构化提取

## 📌 项目简介
本项目为《综合项目实践》大作业。基于 Python 和 Kimi (Moonshot) API，实现将非结构化公文（.doc / .docx）自动识别并提取为结构化 JSON 数据的 Agent 系统。

## ✨ 核心特性
- **纯 Python 底层解析**：不依赖 LibreOffice，使用 `olefile` 直接读取老式 `.doc` 复合文档，精准还原乱序正文。
- **大模型抽取与容错**：接入 Kimi API，实现参数降级重试、JSON 宽松解析与二次纠错机制。
- **状态持久化**：使用 SQLite 进行数据入库，结合 SHA256 实现文件去重。
- **复古风 UI**：基于 Streamlit 构建的“文艺复兴”风格可视化交互界面。

## 🚀 运行说明
1. 安装依赖：
   ```bash
   pip install -r requirements.txt