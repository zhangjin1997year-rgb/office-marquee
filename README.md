# Office 框选改稿 / Office region prompt

DSH 插件：在右侧预览 Word、Excel、PowerPoint 时框选任意区域，写下修改提示词，把「区域截图 + 提示词」一起放进对话输入框。

A DeepSeek Harness bundle: box any region of a Word, Excel, or PowerPoint preview, describe the change you want, and stage the cropped region plus your instruction in the conversation composer.

## 环境要求 / Requirements

- DSH 0.2.2-rc.5（本插件使用该版本的 `ctx.documentPreviews`、`ctx.connection.fetch.register`、`ctx.officeKit`、`ctx.workspaceFiles` 接口；其他版本可能无法注册）。
- 随应用安装的 LibreOffice 组件（DSH 自带的 Office 预览依赖它，缺了会提示渲染服务不可用）。

## 安装 / Install

- **本地目录**：把本目录放到任意位置 → DSH 侧栏 **Plugins（插件）** → 添加插件 → 选择本地目录 → 选中包含 `package.json` 的这一层。装好后新开一个会话（或刷新页面）。
- **npm 包**（发布后）：在插件页的安装入口填包名，例如 `@your-scope/dsh-office-marquee@1.0.1`。
- **Git 仓库**：填 `github:<user>/<repo>#<40 位 commit>`，这样插件页才能检测更新。

## 改名发布前要同时改的三处 / Renaming before publishing

包名出现在三个必须一致的地方，任一不一致插件都不会加载：

1. `package.json` 的 `name`；
2. `cordis.patch.yml` 里 `insert` 行的 `name`；
3. `client.js` 顶部 `window.__ModuleLoader__.load({ id: '<包名>' })` 与同一文件里的 `const ID = '<包名>'`。

发布 npm 还需删掉 `"private": true`，并使用你自己拥有的 scope 或一个未被占用的包名。

## 用法 / Usage

1. 打开一个 Office 文件（文件树、`@` 引用、对话里的文件卡片都可以）。
2. Word / PowerPoint 默认就是「区域框选」预览；Excel 在右上角预览切换菜单里选「区域框选（工作表）」。
3. 点「框选」，在页面上拖出要改的区域；`Esc` 取消。
4. 在下方写修改要求 →「放入输入框」→ 在对话输入框确认后发送。

## 实现与限制 / Implementation and limits

- 浏览器半边注册一个新的文档渲染器，框选与裁剪全部在本地 canvas 完成。
- Host 半边注册 `GET /api/office-marquee.pages`，用会话工作区校验文件、用 Office 转换器渲染 PNG 页面；不缓存文档、不写工作区。
- 预览是位图：不能选文字；单次最多显示前 16 页；特别大的工作表可能超出渲染像素上限，需切回内置表格预览。

详细说明见 [docs/DETAIL.md](docs/DETAIL.md)。
