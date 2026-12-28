# iframe 嵌入 API

本项目支持通过 iframe 嵌入到任何 Web 应用中。推荐架构是：**父系统负责鉴权、下载文件和上传保存结果；iframe 只负责文档编辑**。Token、Cookie、业务接口都留在父系统内，编辑器不需要知道授权细节。

项目内置了完整示例页面 `/embed-demo.html`，包含保存时的 sha256 哈希日志，方便调试。

---

## 嵌入编辑器

```html
<iframe
  id="documentEditor"
  src="https://your-deployment/editor?embed=1"
  style="width: 100%; height: 720px; border: 0"
></iframe>
```

> 编辑器位于 `/editor`，首页 `/` 是纯静态落地页。旧链接 `/?embed=1`、`/?src=`、`/?file=`、`/?new=` 仍然有效——`/` 会带同样的参数跳转到 `/editor`。

控制命令只接受直接父窗口发送的消息。未设置 `embedOrigin` 时，首次接受的父窗口命令会
固定本次编辑器页面的来源，之后来自其他来源的命令会被忽略。
如需从启动时就限制只接受指定来源的消息，增加 `embedOrigin`：

```html
<iframe
  id="documentEditor"
  src="https://your-deployment/editor?embed=1&embedOrigin=https://your-system.example.com"
></iframe>
```

---

## 发送命令

建议每条命令带上 `id`，便于匹配响应：

```js
const iframe = document.getElementById('documentEditor');
const editorOrigin = 'https://your-deployment';

function sendEditorCommand(type, payload = {}) {
  const id = `${Date.now()}-${Math.random().toString(16).slice(2)}`;
  iframe.contentWindow.postMessage({ id, type, payload }, editorOrigin);
  return id;
}

window.addEventListener('message', (event) => {
  if (event.origin !== editorOrigin) return;
  const { id, type, payload } = event.data || {};
  if (!type?.startsWith('document:')) return;

  switch (type) {
    case 'document:ready':
      console.log('编辑器已就绪');
      break;
    case 'document:opened':
      console.log('文档已打开', id, payload);
      break;
    case 'document:saved':
      console.log('保存完成', payload.fileName, payload.file);
      break;
    case 'document:error':
      console.error('操作失败', payload.message);
      break;
  }
});
```

---

## 打开文档

### 通过 URL

> **这个 URL 必须允许 CORS。** 取文件的是浏览器而不是服务器，所以响应里要有覆盖编辑器所在
> 页面的 `Access-Control-Allow-Origin` 头。没有它，请求在编辑器拿到第一个字节之前就被拦掉了；
> URL 上的 `?src=`、`?file=` 同理。这是接入时最容易踩的一脚：如果一个文件手动下载能打开、
> 走编辑器打不开，先看响应头。跨域跳转也要一路带着这个头。
> 加不了的场景（第三方主机、签名 URL、需要鉴权的接口），改由父页面自己 fetch，再用
> `document:open-buffer` 把字节传进来。

```js
sendEditorCommand('document:open-url', {
  url: 'https://example.com/files/demo.xlsx',
  fileName: 'demo.xlsx',
  readonly: false,
});
```

如果 URL 需要授权头，可以传 `fetchOptions`。但对于需要鉴权的文件，更推荐由父系统自己 `fetch` 后传入二进制数据：

```js
sendEditorCommand('document:open-url', {
  url: 'https://example.com/api/files/1',
  fileName: 'demo.xlsx',
  fetchOptions: { headers: { Authorization: `Bearer ${token}` } },
});
```

### 通过本地文件选择

```js
const input = document.createElement('input');
input.type = 'file';
input.accept = '.xlsx,.xls,.csv,.docx,.doc,.pptx,.ppt';
input.onchange = () => {
  sendEditorCommand('document:open-file', { file: input.files[0], readonly: false });
};
input.click();
```

### 通过父系统授权请求（推荐用于受保护文件）

```js
const response = await fetch('/api/files/1', {
  headers: { Authorization: `Bearer ${token}` },
});
const buffer = await response.arrayBuffer();
sendEditorCommand('document:open-buffer', { fileName: 'demo.xlsx', buffer, readonly: false });
```

---

## 只读模式

在打开文档时通过 `readonly` 字段设置，或随时切换：

```js
sendEditorCommand('document:set-readonly', { readonly: true });
```

只读模式下编辑权限关闭，但导出仍然可用：`document:save` 会通过 `document:saved`
返回当前字节（只读禁止的是编辑，不是下载）。embed iframe 内 File 页签的下载
控件在父页没有发起 `document:save` 时，也会触发本地下载。

---

## 保存并上传

保存命令触发编辑器导出当前文档，通过 `document:saved` 返回 `File` 对象。默认保存为当前文档自身的格式（`.docx` 存为 DOCX、`.csv` 存为 CSV……），通过 `targetExt` 指定其他格式。

```js
sendEditorCommand('document:save', { targetExt: 'XLSX' }); // XLSX、DOCX、PPTX、CSV
```

默认情况下，命令会等待编辑器返回**编辑后**的文件。超时则返回 `document:error`，避免误上传原始文件。如需超时时回传原文件，显式开启：

```js
sendEditorCommand('document:save', { targetExt: 'XLSX', returnOriginalOnTimeout: true });
```

父页面拿到文件后上传：

```js
window.addEventListener('message', async (event) => {
  if (event.origin !== editorOrigin) return;
  const { type, payload } = event.data || {};
  if (type !== 'document:saved') return;

  await fetch('/api/files/1', {
    method: 'POST',
    headers: { Authorization: `Bearer ${token}` },
    body: payload.file,
  });
});
```

> **注意：** 不要只用 `file.size` 判断文件是否变化。`.xlsx` 是 zip 压缩包格式，轻微编辑后文件大小可能完全相同。内置的 `/embed-demo.html` 每次保存都会在日志中打印 `sha256` 哈希值，方便调试。

---

## 查询当前状态

```js
sendEditorCommand('document:get-state');
// 响应：{ type: 'document:state', payload: { readonly: false, hasDocument: true, dirty: false } }
```

---

## 跟踪未保存的修改

编辑器会告诉父页面：当前文档是否有父页面尚未拿到的修改。父页面据此决定何时保存（切换文档、空闲定时器、关闭自己的页面），而不必导出没人动过的文档。

```js
window.addEventListener('message', (event) => {
  if (event.origin !== editorOrigin) return;
  const { type, payload } = event.data || {};
  if (type === 'document:dirty-changed') {
    console.log(payload.dirty ? '有未保存的修改' : '已全部保存');
  }
});
```

- `document:dirty-changed` 只在状态翻转时推送，而不是每次按键：第一次编辑后是 `{ dirty: true }`，一次 `document:save` 覆盖了全部修改（或撤销回到保存时的状态）后是 `{ dirty: false }`。
- `document:save` 成功即清除标志：父页面已经拿到字节。导出进行中做的修改不在这份字节里，文档仍保持 dirty——请检查 `document:saved` 的 `payload.dirty`，为 `true` 时再保存一次。
- 父页面一侧上传失败时编辑器无从得知：在上传成功之前请自己保留"需要保存"的状态。
- 带 `returnOriginalOnTimeout: true` 的 `document:save` 永远不会清除标志，因为超时返回的可能是原始文件。
- 打开另一篇文档会把标志重置为 `false`。

---

## 合同审阅模式

可编辑的 Word 文档打开后，发送 `sendEditorCommand('office:word-review', {})`，在当前文档启用本地跟踪修订，新增用绿色下划线，删除用红色删除线。返回 `{ ok: true, reviewerName, tracking }`。颜色仅用于编辑器显示，不写入正文。此操作不修改文件的全局修订设置，也不会接受建议。

使用同一命令传入 `{ reviewerName: '审阅人' }`，更改当前文档后续人工修订的署名。名称去除首尾空白后限 1 至 64 个 UTF-16 码元，禁止控制字符和格式控制符。历史修订、助手署名和账号姓名均保持不变。切换文件后需重新配置。只读文件返回 `READ_ONLY`，非 Word 编辑器返回 `NOT_WORD`，名称无效返回 `BAD_ARGUMENT`。

启用后，编辑区放不下整页宽度时按页宽缩小显示，放得下时恢复 100%。用户自己调过缩放后不再跟随。

纸张始终居中。修订和批注的卡片排在版心右侧，不压正文，宽度随右侧空白而定。空白不够时，纸张只在卡片打开期间向左让开，关闭后回到居中。版心和卡片放不下时，点修订不弹卡片，在右键菜单里同意或否决，批注仍在编辑区内打开。

### 把审查意见写进正文

审阅模式启用后，在 `office:call` 的 `payload` 中加 `author: 'reviewer'`，这次改动以当前审阅人的名义写成修订。不加时仍署助手的名字。未启用审阅模式时返回 `NOT_READY`。

`doc_insert_paragraphs` 的 `like` 参数填一个段落的元素序号，新段落沿用该段的缩进、间距、对齐和字体，不沿用它的编号。

### 撤回一段范围内的修订

发送 `sendEditorCommand('office:revisions-reject', { from, to, authors })`，撤回正文元素 `from` 至 `to`（不含）之间由 `authors` 署名的修订，返回 `{ ok: true, rejected }`。`from` 和 `to` 与 `doc_read` 的元素序号一致，`authors` 至少一个，按显示名精确匹配。范围外的修订和其他人的修订保持不变，新增的整段会一并移除。文件重新打开后没有助手改动的标识时，用这个命令撤回。参数无效返回 `BAD_ARGUMENT`。

## 查看和定位 Word 修订

在 `document:opened` 后发送 `office:revisions`，可按文档顺序读取尚未接受或拒绝的跟踪修订，包括打开文件时已有的修订。普通评论单独存储，不计入修订总数。读取和定位都不会改动正文或作出审阅决定。

这两个命令都通过 `office:result` 应答。父页面应同时核对 `event.origin`、`event.source === iframe.contentWindow` 和外层请求 `id`，在上面的 `document:*` 过滤之前接收这类应答。

- `sendEditorCommand('office:revisions', { offset: 0, limit: 100 })`。两个参数均可省略。`offset` 是从 0 开始的偏移，`limit` 默认为 100，允许 1 至 200 的整数。成功应答的 `payload` 为 `{ ok: true, total, changes }`。每条包含 `id`、`kind`、`text`、`author` 和 `timestamp`。修订类型为 `inserted`、`deleted`、`paragraph_inserted`、`paragraph_deleted` 或 `formatting`。文本预览最多 400 个字符，格式修订可无文本。作者为显示名，缺失时为空串。时间为 Unix 毫秒数，缺失时为 `null`。
- `sendEditorCommand('office:revision-show', { id: change.id })`。使用列表返回的修订标识，在编辑器内选中该处并显示原生审阅气泡。成功返回 `{ ok: true, shown: true }`。不要持久化修订标识，切换文件或重新加载编辑器时需丢弃旧列表。

失败时返回 `{ ok: false, code, message }`。若修订已变化导致 `NO_SUCH_REVISION`，重新读取列表并让用户重新选择。同一文档可能存在作者、时间和内容完全相同的多处修订，不可用这些字段或旧行号代替标识定位。

---

## 消息类型参考

| 方向            | 类型                        | 说明                                       |
| --------------- | --------------------------- | ------------------------------------------ |
| 父页面 → iframe | `document:open-url`         | 通过 URL 打开文档                          |
| 父页面 → iframe | `document:open-file`        | 通过 `File` / `Blob` 打开文档              |
| 父页面 → iframe | `document:open-buffer`      | 通过 `ArrayBuffer` / `Uint8Array` 打开文档 |
| 父页面 → iframe | `document:set-readonly`     | 设置只读或可编辑                           |
| 父页面 → iframe | `document:save`             | 保存并返回 `File`                          |
| 父页面 → iframe | `document:get-state`        | 查询当前状态                               |
| iframe → 父页面 | `document:ready`            | 编辑器初始化完成                           |
| iframe → 父页面 | `document:opened`           | 文档打开完成                               |
| iframe → 父页面 | `document:readonly-changed` | 只读状态已切换                             |
| iframe → 父页面 | `document:saved`            | 保存完成，返回文件（含 `dirty`）           |
| iframe → 父页面 | `document:dirty-changed`    | 未保存标志翻转（`{ dirty }`）              |
| iframe → 父页面 | `document:state`            | 当前状态响应                               |
| iframe → 父页面 | `document:error`            | 操作失败                                   |
