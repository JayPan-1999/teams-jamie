# Teams-Jamie

[中文](#中文说明) | [English](#english)

## 中文说明

### 项目简介

Teams-Jamie 是一个运行在 Microsoft Teams 中的 AI Agent，基于 Microsoft Teams SDK、Azure OpenAI 和 Microsoft Graph API 实现。它除了基础对话能力外，还可以读取用户上传的文件、创建 Teams 在线会议、创建群聊，以及读取 SharePoint 列表数据。

### 当前功能

- 与用户进行多轮对话
- 读取并分析上传的文件内容
- 支持的文件类型包括：PDF、DOCX、PPTX、XLSX、TXT 以及常见代码/文本文件
- 创建 Microsoft Teams 在线会议
- 创建 Microsoft Teams 群聊
- 搜索 SharePoint 站点
- 查询 SharePoint 站点下的列表
- 读取 SharePoint 列表项数据
- 自动识别用户消息中的“我 / me / myself”，并解析为当前用户邮箱
- 在 AI 生成结果期间显示 Teams 原生“思考中 / typing”动效

### 关键实现方式

- 对话与函数调用：`src/app/app.ts`
- Graph API 封装：`src/app/graphClient.ts`
- 文件解析：`src/app/fileProcessing.ts`
- 会议创建：`src/app/functions/meetingFunction.ts`
- 群聊创建：`src/app/functions/groupChatFunction.ts`
- SharePoint 查询：`src/app/functions/sharepointFunction.ts`
- SharePoint 别名映射：`src/app/sharepointConfig.ts`
- Agent 系统提示词：`src/app/instructions.txt`

### PDF 支持说明

项目已移除对 `pdf-parse` 的依赖，改为使用 `pdf2json` 在 Node.js 服务端解析 PDF 文本，以避免 `DOMMatrix`、`ImageData`、`Path2D` 等浏览器 API 在 Azure App Service 中缺失导致的启动失败。

注意：

- 扫描版 PDF 或纯图片 PDF 可能提取不到文本
- 复杂排版 PDF 的文本顺序可能不完全理想

### 本地运行前置条件

- Node.js 20 或 22
- Microsoft 365 Agents Toolkit VS Code 扩展，或 Microsoft 365 Agents Toolkit CLI
- Azure OpenAI 资源
- 若需要会议、群聊、SharePoint 功能，还需要正确配置 Microsoft Graph 权限

### 环境变量

主要配置位于环境文件中，对应代码见 `src/config.ts`：

- `CLIENT_ID`
- `BOT_TYPE`
- `TENANT_ID`
- `CLIENT_SECRET`
- `AZURE_OPENAI_API_KEY`
- `AZURE_OPENAI_ENDPOINT`
- `AZURE_OPENAI_DEPLOYMENT_NAME`

### 启动方式

1. 配置环境变量和 Azure OpenAI 参数
2. 安装依赖：`npm install`
3. 本地开发：`npm run dev:teamsfx`
4. 构建：`npm run build`
5. 如需在 Microsoft 365 Agents Playground 中调试，可使用 VS Code F5 或对应 task

### Graph 权限建议

根据当前功能，通常至少需要以下 Microsoft Graph 应用权限：

- `Calendars.ReadWrite` 或 `OnlineMeetings.ReadWrite.All`
- `Chat.Create`
- `Sites.Read.All`

实际以你的租户安全策略和落地方案为准。

## English

### Overview

Teams-Jamie is an AI agent for Microsoft Teams built with Microsoft Teams SDK, Azure OpenAI, and Microsoft Graph API. In addition to general chat, it can read uploaded files, create Teams online meetings, create group chats, and read SharePoint list data.

### Current Features

- Multi-turn chat with users
- Read and analyze uploaded files
- Supported file types: PDF, DOCX, PPTX, XLSX, TXT, and common code/text files
- Create Microsoft Teams online meetings
- Create Microsoft Teams group chats
- Search SharePoint sites
- List SharePoint lists and document libraries
- Read SharePoint list items
- Resolve references such as `me`, `I`, `myself`, and `我` to the current user's email
- Show the native Teams typing indicator while the model is generating a response

### Key Implementation Files

- Conversation orchestration: `src/app/app.ts`
- Graph API wrapper: `src/app/graphClient.ts`
- File extraction: `src/app/fileProcessing.ts`
- Meeting creation: `src/app/functions/meetingFunction.ts`
- Group chat creation: `src/app/functions/groupChatFunction.ts`
- SharePoint data access: `src/app/functions/sharepointFunction.ts`
- SharePoint alias mapping: `src/app/sharepointConfig.ts`
- System instructions: `src/app/instructions.txt`

### PDF Support Notes

The project no longer uses `pdf-parse`. It now uses `pdf2json` to extract PDF text fully on the Node.js server side, avoiding browser-only APIs such as `DOMMatrix`, `ImageData`, and `Path2D`, which caused runtime failures on Azure App Service.

Notes:

- Scanned PDFs or image-only PDFs may not contain extractable text
- Complex layouts may produce text in an imperfect reading order

### Prerequisites

- Node.js 20 or 22
- Microsoft 365 Agents Toolkit VS Code extension, or Microsoft 365 Agents Toolkit CLI
- An Azure OpenAI resource
- Proper Microsoft Graph permissions if you want meeting, chat, and SharePoint features to work

### Environment Variables

The main runtime configuration is defined in `src/config.ts` and comes from environment files:

- `CLIENT_ID`
- `BOT_TYPE`
- `TENANT_ID`
- `CLIENT_SECRET`
- `AZURE_OPENAI_API_KEY`
- `AZURE_OPENAI_ENDPOINT`
- `AZURE_OPENAI_DEPLOYMENT_NAME`

### Run the Project

1. Configure the environment variables and Azure OpenAI settings
2. Install dependencies with `npm install`
3. Start local development with `npm run dev:teamsfx`
4. Build with `npm run build`
5. For Microsoft 365 Agents Playground debugging, use VS Code F5 or the provided tasks

### Recommended Graph Permissions

Depending on your deployment model, the app usually needs at least these Microsoft Graph application permissions:

- `Calendars.ReadWrite` or `OnlineMeetings.ReadWrite.All`
- `Chat.Create`
- `Sites.Read.All`

Adjust them as needed for your tenant security requirements.
