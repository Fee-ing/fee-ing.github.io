/*
 * 大文件下载用的 Service Worker（配合 src/pages/Transfer/pairdrop/download.js）。
 *
 * 提供两种能力：
 *
 * 1. **流式下载（pd-stream-open）** —— 接收端主链路。
 *    页面把 WebRTC 分片边收边通过 MessageChannel 推过来，这里用 ReadableStream
 *    拼成一个标准 HTTP 响应（带 Content-Length 与 Content-Disposition）。
 *    对手机自带浏览器来说这就是一次普通网络下载，原生下载器从第 1 秒就开始
 *    边收边写盘，不需要等整个文件收完再合成，因此不受 Blob 存储配额限制、
 *    也不会出现「传完了但下载任务卡在 0%」。
 *
 * 2. **Blob 下载（pd-store）** —— 兼容链路（不支持流式的环境 / 多文件 zip）。
 *
 * ⚠️ 必须像真正的文件服务器一样响应 HEAD / Range / 重复 GET：
 *    浏览器的下载管理器经常会先探测一次、再正式请求，甚至带 Range 重试。
 *    早期版本在「第一次命中」后就删掉条目，导致正式请求只拿到十几字节的错误
 *    响应 —— 表现为下载下来的 mp4 只有 1~2KB。
 *
 * 只拦截带 __pd-download__ 前缀的请求，其余请求全部交回网络，不参与缓存。
 */

const PREFIX = '__pd-download__';
/** Blob 条目保留时间：给下载管理器留出「探测 → 正式请求 → 断点重试」的窗口 */
const RETENTION = 10 * 60 * 1000;
/** 最多同时保留几份 Blob，避免长期驻留引用 */
const MAX_ENTRIES = 6;

/** Blob 条目：id → { file, name, at, timer } */
const store = new Map();
/** 流式条目：id → live entry */
const streams = new Map();

self.addEventListener('install', () => {
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  // 立即接管已有页面，否则首次注册后当前页还不受控、拦不到下载请求
  event.waitUntil(self.clients.claim());
});

/* ------------------------------- 通用工具 ------------------------------- */

function contentDisposition(name) {
  const fallback = String(name || 'file')
    .replace(/[^\x20-\x7e]/g, '_')
    .replace(/["\\]/g, '_');
  const encoded = encodeURIComponent(name || 'file');
  return `attachment; filename="${fallback}"; filename*=UTF-8''${encoded}`;
}

/**
 * 统一响应头。
 * Content-Type 固定为 application/octet-stream：移动端浏览器对
 * `video/mp4` + attachment 的组合有概率（部分厂商定制内核）把它当成
 * 媒体流处理而不是落盘下载，八位字节流是最稳的「这就是个文件」信号。
 */
function baseHeaders(name, length) {
  return {
    'Content-Type': 'application/octet-stream',
    'Content-Disposition': contentDisposition(name),
    'Content-Length': String(length),
    // 供页面侧 HEAD 自检：确认这个链接确实由 SW 提供，
    // 探测失败就直接降级，避免把站点首页存成 .mp4
    'X-PD-Download': '1',
    'Accept-Ranges': 'bytes',
    'Cache-Control': 'no-store, no-transform',
  };
}

/* ------------------------------ Blob 条目 ------------------------------- */

function trim() {
  while (store.size > MAX_ENTRIES) {
    let oldestKey = null;
    let oldestAt = Infinity;
    for (const [key, entry] of store) {
      if (entry.at < oldestAt) {
        oldestAt = entry.at;
        oldestKey = key;
      }
    }
    if (oldestKey === null) break;
    clearTimeout(store.get(oldestKey)?.timer);
    store.delete(oldestKey);
  }
}

/** 解析 Range 头，返回 206 响应；无法解析则返回 null 交给整段响应 */
function partialResponse(entry, rangeHeader) {
  const match = /^bytes=(\d*)-(\d*)$/.exec(String(rangeHeader || '').trim());
  if (!match) return null;
  const [, startRaw, endRaw] = match;
  if (!startRaw && !endRaw) return null;

  const size = entry.file.size;
  const start = startRaw ? Number(startRaw) : Math.max(0, size - Number(endRaw));
  const end = startRaw && endRaw ? Math.min(Number(endRaw), size - 1) : size - 1;
  if (!Number.isFinite(start) || !Number.isFinite(end) || start > end || start >= size) return null;

  const chunk = entry.file.slice(start, end + 1);
  return new Response(chunk, {
    status: 206,
    headers: {
      ...baseHeaders(entry.name, chunk.size),
      'Content-Range': `bytes ${start}-${end}/${size}`,
    },
  });
}

/* ------------------------------ 流式条目 -------------------------------- */

/**
 * 建立一个「直播」下载：ReadableStream 由页面推分片驱动。
 *
 * 背压策略：每块入队后只有 `desiredSize > 0` 才回 ack，否则把 ack 挂起，
 * 等下载器把队列消费掉（pull）再放行。页面侧是「写一块等一个 ack」的串行
 * 写入，于是背压能一路传回 WebRTC 接收循环，直到发送端 —— 内存里最多
 * 只压着 1~2 块数据，几百 MB 的文件也不会把手机压爆。
 */
function openLiveStream({ id, name, size }, port) {
  const entry = {
    name: name || 'file',
    size: Number(size) || 0,
    at: Date.now(),
    received: 0,
    closed: false,
    cancelled: false,
    pendingAck: false,
    controller: null,
    port,
  };

  entry.stream = new ReadableStream(
    {
      start(controller) {
        entry.controller = controller;
      },
      pull() {
        /*
         * 下载器腾出空间：把挂起的 ack 放行，让页面继续推分片。
         * 注意不能在 pull 里同步 resolve —— 我们的数据源是「页面主动推」，
         * pull 立即返回会让流式机器反复空转（忙循环），所以这里返回一个
         * 在「下一块数据入队」时才 resolve 的 Promise，保证一轮只有一次 pull。
         */
        if (entry.pendingAck && !entry.cancelled) {
          entry.pendingAck = false;
          entry.port?.postMessage({ type: 'ack' });
        }
        return new Promise((resolve) => {
          entry.pullResolve = resolve;
        });
      },
      cancel() {
        entry.cancelled = true;
        // 用户在下载管理器里取消 / 浏览器放弃：通知页面中止传输
        entry.port?.postMessage({ type: 'aborted' });
      },
    },
    { highWaterMark: 2 },
  );

  streams.set(id, entry);

  if (port) {
    port.onmessage = (event) => {
      const msg = event.data || {};

      if (msg.chunk) {
        const bytes = new Uint8Array(msg.chunk);
        entry.received += bytes.byteLength;
        if (!entry.cancelled) {
          try {
            entry.controller.enqueue(bytes);
          } catch {
            entry.cancelled = true;
          }
        }

        // 放行上一轮挂起的 pull，让流式机器继续取数（避免忙循环）
        const wake = entry.pullResolve;
        entry.pullResolve = null;
        wake?.();

        if (entry.cancelled) {
          port.postMessage({ type: 'aborted' });
        } else if (entry.controller.desiredSize > 0) {
          port.postMessage({ type: 'ack' });
        } else {
          entry.pendingAck = true;
        }
        return;
      }

      if (msg.done) {
        entry.closed = true;
        try {
          entry.controller.close();
        } catch {
          /* 已关闭 */
        }
        return;
      }

      if (msg.error) {
        entry.cancelled = true;
        entry.closed = true;
        try {
          entry.controller.error(new Error(String(msg.error)));
        } catch {
          /* 已关闭 */
        }
      }
    };

    port.postMessage({ type: 'ready' });
  }
}

/* -------------------------------- 消息 ---------------------------------- */

self.addEventListener('message', (event) => {
  const data = event.data || {};

  if (data.type === 'pd-stream-open' && data.id) {
    openLiveStream(data, event.ports && event.ports[0]);
    return;
  }

  if (data.type !== 'pd-store' || !data.id || !data.file) return;

  store.set(data.id, { file: data.file, name: data.name || 'file', at: Date.now() });
  trim();
  // 回执：页面要等文件真的放进来了再触发下载，避免竞态导致空文件
  const port = event.ports && event.ports[0];
  if (port) port.postMessage({ ok: true });
});

/* -------------------------------- 拦截 ---------------------------------- */

self.addEventListener('fetch', (event) => {
  const url = new URL(event.request.url);
  if (url.origin !== self.location.origin) return;

  const index = url.pathname.indexOf(PREFIX);
  if (index < 0) return;

  const rest = url.pathname.slice(index + PREFIX.length + 1);
  const id = rest.split('/')[0];

  /* 1. 流式下载：直接把这个 Response 当作「服务器返回的文件」 */
  const live = streams.get(id);
  if (live) {
    if (event.request.method === 'HEAD') {
      event.respondWith(
        new Response(null, { status: 200, headers: baseHeaders(live.name, live.size) }),
      );
      return;
    }
    /*
     * 同一条流只能被消费一次。正常流程里 anchor 只会触发一次请求，
     * 但如果浏览器重发（下载被取消后重试等），这里明确拒绝，
     * 避免构造 Response 时抛错把整个 worker 卡住。
     */
    if (live.responded) {
      event.respondWith(
        new Response('download already started', {
          status: 409,
          headers: { 'Content-Type': 'text/plain' },
        }),
      );
      return;
    }
    live.responded = true;
    if (live.size > 0) {
      event.respondWith(
        new Response(live.stream, { status: 200, headers: baseHeaders(live.name, live.size) }),
      );
    } else {
      // 大小未知（极少见）：不给 Content-Length，交给浏览器按流式处理
      const headers = baseHeaders(live.name, 0);
      delete headers['Content-Length'];
      event.respondWith(new Response(live.stream, { status: 200, headers }));
    }
    return;
  }

  /* 2. Blob 下载：整份文件已经在手，按普通静态文件响应 */
  const entry = store.get(id);
  if (!entry) {
    // 文件没交过来（Worker 被回收 / 链接被重复打开）：明确失败，
    // 不要让请求落到 SPA 上把页面刷成首页
    event.respondWith(
      new Response('download expired', { status: 410, headers: { 'Content-Type': 'text/plain' } }),
    );
    return;
  }

  // 不在这里删除条目：下载管理器常常「先探测再请求」，甚至带 Range 分段重试
  clearTimeout(entry.timer);
  entry.timer = setTimeout(() => store.delete(id), RETENTION);

  if (event.request.method === 'HEAD') {
    event.respondWith(new Response(null, { status: 200, headers: baseHeaders(entry.name, entry.file.size) }));
    return;
  }

  const ranged = partialResponse(entry, event.request.headers.get('range'));
  if (ranged) {
    event.respondWith(ranged);
    return;
  }

  event.respondWith(
    new Response(entry.file, { status: 200, headers: baseHeaders(entry.name, entry.file.size) }),
  );
});
