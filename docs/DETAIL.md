# Office 框选改稿 / Office region prompt

在 DSH 右侧预览 Word、Excel、PowerPoint 时，直接在页面上拖出一个矩形区域，并在下方写下"这块要怎么改"，把裁剪后的图片和提示词一起放进对话输入框。

Drag a rectangle over a Word, Excel, or PowerPoint preview, describe how that region should change, and add the cropped image plus the instruction to the conversation composer.

## 功能 / What it does

- **自带渲染器**：为 `.doc` `.docx` `.ppt` `.pptx`（以及按需的 `.xls` `.xlsx`）注册"区域框选"预览，把页面渲染成图片显示。Word、PowerPoint 逐页显示；Excel 按可见工作表显示使用区域。
- **自由框选**：工具栏的"框选"打开后，在任意页面上按住拖动即可框出矩形；松开后按原始分辨率裁剪（不放大、不模糊），选中区域保持高亮，`Esc` 或"清除"取消。
- **修改提示词**：框选后预览底部出现编辑条——左侧是裁剪缩略图与尺寸，右侧是提示词输入框。"放入输入框"把图片作为附件、提示词作为文字写入当前会话的输入框，由你确认后按 Enter 发送（`Ctrl+Enter` 也能触发）。
- **原生外观**：颜色、圆角、字号全部使用宿主主题变量，自动跟随明暗主题。

## 使用 / Usage

1. 在右侧边栏打开一个 Office 文件（文件树、`@` 引用、对话里的文件卡片都可以）。
2. Word / PowerPoint：预览顶部确认渲染器是"区域框选"（内置预览仍在右上角的切换菜单里）。
   Excel：内置表格预览仍是默认；在右上角的预览切换菜单里选"区域框选（工作表）"即可进入框选模式。
3. 点"框选"，在页面上拖出要改的区域。
4. 在下方输入修改要求，点"放入输入框"，检查对话输入框里的图片和文字后发送。

## 实现 / How it works

- **浏览器半边**（`client.js`）：通过 `ctx.documentPreviews.register()` 注册渲染器，在 `sidebar.right.tab.document` 槽位注册预览主体；框选、裁剪都在本地 canvas 完成，图片不会离开这台机器。
- **Host 半边**（`index.js`）：在 Connection 的鉴权路由表上注册 `GET /api/office-marquee.pages`，用 `workspaceFiles` 校验路径与版本、用共享的 `officeKit` 渲染器输出 PNG 页面；不缓存文档、不写工作区。
- **发送**：走 `ctx.conversation.createDrafts()` 和会话输入面板的 `addAttachments` / `setDraft`，图片作为普通附件出现在输入框里，可以继续编辑、删除或改文字。

## 限制 / Limits

- 这是**预览**：页面是位图，不能像 PDF 预览那样选中文字；要复制文字或编辑表格，请用右上角切换回内置预览。
- 单次预览最多显示前 16 页，更长的文档只渲染前 16 页。
- Excel 的框选渲染器一次渲染所有可见工作表；特别大的表格可能因渲染像素上限失败并给出提示，此时切回内置表格预览即可。
- 需要随应用安装的 LibreOffice 组件；缺失时预览会说明渲染服务不可用，并在失败时提示。
- 框选按当前显示尺寸换算到原始像素：页面在屏幕上越大，裁剪越精确。
- 如果输入框正处于"发送中"，图片会暂时放不进去；此时会把裁剪图复制到剪贴板并提示，可手动粘贴。
