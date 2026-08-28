# Kimi for Outlook

一个类似 "Claude in Outlook" 的 AI 邮件助手加载项（Outlook Add-in），由 Kimi（Moonshot AI）驱动。

**生产地址：** https://kimi-for-outlook.vercel.app
**清单文件（用于安装）：** https://kimi-for-outlook.vercel.app/manifest.xml

## 功能

| 功能 | 说明 |
|------|------|
| ✉️ AI 回复邮件 | 读取当前邮件，一键生成回复；阅读模式下直接打开预填好的回复/全部回复窗口，撰写模式下插入光标处或替换全文 |
| 📅 创建会议 | AI 从邮件内容推断会议主题、时间、地点、与会人、议程，生成可编辑卡片，一键打开 Outlook 会议邀请窗口 |
| 📋 邮件模板 | 静态模板直接插入正文；AI 模板结合当前邮件生成内容后插入；支持自定义增删 |
| ✍️ 签名生成 | 填写姓名/职位/联系方式，三种风格生成 HTML 签名，一键插入正文 |
| 📝 总结 / ✨ 润色 | 总结邮件要点与待办；润色正在撰写的正文 |
| 💬 自由对话 | 针对当前邮件上下文自由提问、起草内容 |

所有 AI 生成内容都带有「插入光标处 / 替换全文 / 生成回复窗口」按钮，直接进入当前邮件。

## 配置 API Key（二选一）

1. **服务端（推荐）**：在 Vercel 项目环境变量中设置
   ```bash
   vercel env add MOONSHOT_API_KEY   # 已配置
   ```
   本项目当前已配置的环境变量：
   - `MOONSHOT_API_KEY`：Kimi Code（会员编程套餐）Key，`sk-kimi-` 开头
   - `LLM_BASE_URL`：`https://api.kimi.com/coding/v1`（OpenAI 兼容，代理会自动携带所需的 User-Agent）
   - `LLM_MODEL`：`kimi-for-coding`
   
   如果你使用的是开放平台按量计费 Key（`sk-` 开头），把 `LLM_BASE_URL` 改为 `https://api.moonshot.cn/v1`、`LLM_MODEL` 改为如 `kimi-k2.5` 即可。
2. **客户端**：打开加载项「⚙️ 设置」页，填入 API Key / 接口地址 / 模型（仅保存在本机浏览器，会覆盖服务端配置）。

## 安装到 Outlook

### Outlook 网页版 / 新 Outlook for Windows
1. 打开 Outlook → 打开任意邮件 → 工具栏「⋯」（更多操作）→ **获取加载项** → **我的加载项** → **添加自定义加载项** → **从 URL 添加**，填入：
   `https://kimi-for-outlook.vercel.app/manifest.xml`
2. 或选择「从文件添加」，上传本仓库的 `manifest.xml`。

### 经典 Outlook for Windows（管理员集中部署）
在 Microsoft 365 管理中心 → 集成应用（Integrated apps）→ 上传自定义应用，选择上述清单。

安装后，在邮件阅读/撰写窗口的功能区会出现 **「Kimi 助手」** 按钮，点击即可打开侧边助手面板（支持固定）。

### 更新或客户端加载异常

如果任务窗格一直空白、停在加载状态，或 Outlook 仍显示旧版本：

1. 在 Outlook「我的加载项」中删除旧版 Kimi for Outlook。
2. 完全退出并重新打开 Outlook。
3. 重新添加项目根目录的 `manifest.xml`，不要上传 `taskpane.html`。
4. 如果仍然使用旧缓存，关闭 Outlook 后执行 `npx office-addin-cache clear`，再重新添加 manifest。

## 本地开发

```bash
npm run dev          # 浏览器预览任务窗格 UI（无 Office API），默认 http://localhost:7100/
vercel dev           # 含 /api/chat 的完整本地调试（需先配置 MOONSHOT_API_KEY）
vercel --prod        # 部署
```

## 目录结构

```
├── manifest.xml          # Outlook 加载项清单（安装用）
├── public/               # 静态资源（Vercel 自动托管）
│   ├── manifest.xml      # 同上，供 URL 方式安装
│   ├── taskpane.html     # 任务窗格 UI（助手/模板/签名/设置）
│   ├── taskpane.css
│   ├── taskpane.js       # Office.js 交互逻辑
│   └── assets/           # 图标
├── api/chat.js           # Serverless LLM 代理（Moonshot/Kimi）
└── scripts/dev-server.js # 本地预览服务器
```

## 兼容性说明

- 「创建会议」依赖 `displayNewAppointmentForm`（Mailbox 1.9+），旧版本 Outlook 会提示不支持。
- 移动端（Outlook iOS/Android）暂未适配，仅桌面端与网页版。
- 「插入正文」类操作仅在撰写/回复窗口可用；阅读模式下会自动改为打开回复窗口。
