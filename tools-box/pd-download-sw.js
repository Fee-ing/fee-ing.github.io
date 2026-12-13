/*
 * 大文件下载用的 Service Worker（配合 src/pages/Transfer/pairdrop/download.js）。
 *
 * 思路同 StreamSaver.js：页面把收到的 File 通过 postMessage 交给这里
 * （结构化克隆按引用传递，不会复制数据），随后页面导航到
 * `<base>/__pd-download__/<id>/<name>`，由本 Worker 拼出一个带
 * Content-Disposition 的响应。浏览器看到的是「一个正常网络下载」，
 * 因此有真实进度、能写入下载目录，也不会像 blob: URL 那样受配额
 * （Android 上约可用磁盘的 1/20）和页面生命周期影响。
 *
 * 只拦截带 __pd-download__ 前缀的请求，其余请求全部交回网络，不参与缓存。
 */

const PREFIX = '__pd-download__';
/** id → { file, name }，下载开始时即取走，不在内存里堆积 */
const store = new Map();

self.addEventListener('install', () => {
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  // 立即接管已有页面，否则首次注册后当前页还不受控、拦不到下载请求
  event.waitUntil(self.clients.claim());
});

self.addEventListener('message', (event) => {
  const data = event.data || {};
  if (data.type !== 'pd-store' || !data.id || !data.file) return;
  store.set(data.id, { file: data.file, name: data.name || 'file' });
  // 回执：页面要等文件真的放进来了再触发下载，避免竞态导致 0 字节
  const port = event.ports && event.ports[0];
  if (port) port.postMessage({ ok: true });
});

function contentDisposition(name) {
  const fallback = String(name || 'file').replace(/[^\x20-\x7e]/g, '_').replace(/["\\]/g, '_');
  const encoded = encodeURIComponent(name || 'file');
  return `attachment; filename="${fallback}"; filename*=UTF-8''${encoded}`;
}

self.addEventListener('fetch', (event) => {
  const url = new URL(event.request.url);
  if (url.origin !== self.location.origin) return;

  const index = url.pathname.indexOf(PREFIX);
  if (index < 0) return;

  const rest = url.pathname.slice(index + PREFIX.length + 1);
  const id = rest.split('/')[0];
  const entry = store.get(id);

  if (!entry) {
    // 文件没交过来（Worker 被回收 / 链接被重复打开）：明确失败，
    // 不要让请求落到 SPA 上把页面刷成首页
    event.respondWith(
      new Response('download expired', { status: 410, headers: { 'Content-Type': 'text/plain' } }),
    );
    return;
  }

  store.delete(id);

  event.respondWith(
    new Response(entry.file, {
      status: 200,
      headers: {
        'Content-Type': entry.file.type || 'application/octet-stream',
        'Content-Disposition': contentDisposition(entry.name),
        'Content-Length': String(entry.file.size),
        // 这是一次性的下载流，任何环节都不要缓存
        'Cache-Control': 'no-store, no-transform',
      },
    }),
  );
});
