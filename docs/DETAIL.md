# Office 框选改稿 / Office region prompt

在 DSH 右侧预览 Word、Excel、PowerPoint 时，直接在页面上拖出矩形区域，在框下写下"这块要怎么改"，可以连续框多个区域，最后按编号一次性放进对话输入框。

Drag any number of regions over a Word, Excel, or PowerPoint preview, type what each one should become right under its box, and stage them all as one numbered set in the conversation composer.

## 功能 / What it does

- **自带渲染器**：为 `.doc` `.docx` `.ppt` `.pptx`（以及按需的 `.xls` `.xlsx`）注册"区域框选"预览，把页面渲染成图片显示。Word、PowerPoint 逐页显示；Excel 按可见工作表显示使用区域。
- **框下即写**：松开鼠标后，输入框直接出现在矩形框下方；**不显示截图缩略图**，选中范围就是页面上的那个框本身。
- **多区域**：可连续框出多个区域，每个区域有自己的提示词；框角上的编号用于切换编辑，`Esc`/「✓」收起，空框自动丢弃，`×` 删除。
- **一次发送**：工具栏的「放入输入框（N）」把所有已写要求的区域，按编号把截图依次附上、并生成同样编号的修改说明，一次性写进对话输入框，由你确认后按 Enter。
- **原生外观**：颜色、圆角、字号全部使用宿主主题变量，自动跟随明暗主题。

## 使用 / Usage

1. 在右侧边栏打开一个 Office 文件（文件树、`@` 引用、对话里的文件卡片都可以）。
2. Word / PowerPoint：预览顶部确认渲染器是"区域框选"（内置预览仍在右上角的切换菜单里）。
   Excel：内置表格预览仍是默认；在右上角的预览切换菜单里选"区域框选（工作表）"即可进入框选模式。
3. 点"框选"，在页面上拖出区域，直接在框下写要求；继续拖出更多区域。
4. 点"放入输入框（N）"，检查对话输入框里的图片与文字后发送。

## 实现 / How it works

- **浏览器半边**（`client.js`）：通过 `ctx.documentPreviews.register()` 注册渲染器，在 `sidebar.right.tab.document` 槽位注册预览主体；框选、裁剪在本地 canvas 完成，图片不离开这台机器。矩形框以页面图片自身的像素坐标保存，用同一 viewBox 的 SVG 覆盖层绘制——窗口缩放、编辑框出现、滚动都不会让框偏移，裁出的图片与框严格一致。
- **发送**：所有区域走一次 `ctx.conversation.createDrafts()` + 会话输入面板的 `addAttachments`/`setDraft`；一个区域一个附件，附件顺序与提示词编号一致，因此可以一次改多处。
- **Host 半边**（`index.js`）：在 Connection 的鉴权路由表上注册 `GET /api/office-marquee.pages`，用 `workspaceFiles` 校验路径与版本、用共享的 `officeKit` 渲染器输出 PNG 页面；不缓存文档、不写工作区。

## 限制 / Limits

- 这是**预览**：页面是位图，不能像 PDF 预览那样选中文字；要复制文字或编辑表格，请用右上角切换回内置预览。
- 单次预览最多显示前 16 页，更长的文档只渲染前 16 页。
- Excel 的框选渲染器一次渲染所有可见工作表；特别大的表格可能因渲染像素上限失败并给出提示，此时切回内置表格预览即可。
- 需要随应用安装的 LibreOffice 组件；缺失时预览会说明渲染服务不可用。
- 框选按当前显示尺寸换算到原始像素：页面在屏幕上越大，裁剪越精确。
- 没写提示词的区域不会发送；对话正在发送上一条消息时，放入会失败并提示稍后再试。
