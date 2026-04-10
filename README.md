# poly language

一个基于 `React + Vite` 的前端多语言翻译工作台，支持：

- 导入 / 导出 JSON，并展示所有 key
- 术语库维护与近似术语推荐
- 在导航栏填写 AI 网站、Key、模型
- 生成并编辑发送给 AI 的提示词
- 将翻译数据、术语库、AI 账户、历史记录和工作文件写入用户选择的本地文件夹
- 刷新页面后重新读取已授权的工作文件夹，并恢复历史记录

## 本地启动

```bash
npm install
npm run dev
```

构建生产版本：

```bash
npm run build
```

## Cloudflare Pages 部署

这个项目是纯前端静态站点，适合直接部署到 Cloudflare Pages。

- Framework preset: `Vite`
- Build command: `npm run build`
- Build output directory: `dist`
- Node.js: 建议使用 `20` 或 Cloudflare 默认的当前稳定版本

如果你是从 Git 仓库接入 Cloudflare Pages，推送后会自动执行上面的构建命令并发布 `dist` 目录。

项目里已经补了 [public/_headers](/Users/mac/Desktop/多语言操作台/public/_headers)，用于静态资源缓存和基础安全响应头。

## 工作区结构

当你在页面里选择文件夹后，应用会在目标目录下创建 `.poly-language/`，并维护这些文件：

- `.poly-language/state.json`
- `.poly-language/history.json`
- `.poly-language/terms.json`
- `.poly-language/accounts.json`
- `.poly-language/working/<sourceLocale>.json`
- `.poly-language/working/<targetLocale>.json`
- `.poly-language/exports/*.json`

## AI 接入说明

- “AI 网站”填写兼容 OpenAI Chat Completions 的根地址，例如 `https://api.openai.com`
- 页面会自动补成 `/v1/chat/completions`
- 翻译前会先根据当前 key 和源文案，从术语库中筛选相近术语
- 命中的术语会自动注入提示词，你仍然可以在发送前手动修改 `System Prompt` 和 `User Prompt`
