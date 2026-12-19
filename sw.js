/* 海春暖院 · 经营财务系统 PWA 离线缓存脚本（联网优先 Network-First + 跳过旧 HTTP 缓存 + 离线兜底） */
const CACHE_NAME = "haichun-cost-pwa-v6";

const CORE_ASSETS = [
  "./",
  "./index.html",
  "./manifest.json",
  "./icon-192.png",
  "./icon-512.png",
  "./hero.jpg"
];

const EXTERNAL_ASSETS = [
  "https://www.gstatic.com/antigravity/web/dev/tailwindcss.min.js"
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then(async (cache) => {
      // 强制绕过浏览器旧 HTTP 缓存拉取最新壳资源
      await Promise.all(
        CORE_ASSETS.map(async (url) => {
          try {
            const res = await fetch(new Request(url, { cache: "reload" }));
            if (res && res.ok) await cache.put(url, res);
          } catch (_) {}
        })
      );
      // 外部 Tailwind 脚本采用尽力预缓存，避免偶发跨域或弱网阻塞安装
      await Promise.all(
        EXTERNAL_ASSETS.map(async (url) => {
          try {
            const res = await fetch(new Request(url, { mode: "no-cors" }));
            if (res) await cache.put(url, res);
          } catch (_) {}
        })
      );
    }).then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k.startsWith("haichun-cost-pwa-") && k !== CACHE_NAME).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;

  let url;
  try {
    url = new URL(req.url);
  } catch (_) {
    return;
  }

  // 仅处理 http/https 请求
  if (url.protocol !== "http:" && url.protocol !== "https:") return;

  // 关键防坑：Supabase 云同步 API 请求一律直接放行，不拦截、不缓存
  if (url.hostname.includes("supabase.co") || req.url.includes("supabase.co")) {
    return;
  }

  // 页面导航与同域静态壳强制向服务器做 ETag 校验（跳过 GitHub Pages 10 分钟强缓存）
  const isNav = req.mode === "navigate";
  const sameOrigin = url.origin === self.location.origin;
  const netReq = (isNav || (sameOrigin && (url.pathname.endsWith(".html") || url.pathname.endsWith("/") || url.pathname.endsWith("manifest.json"))))
    ? new Request(req, { cache: "no-cache" })
    : req;

  // 联网优先（Network-First）：有网时优先获取最新代码并刷新缓存；断网/弱网时回退本地缓存
  event.respondWith(
    fetch(netReq)
      .then((res) => {
        if (res && (res.ok || res.type === "opaque")) {
          const copy = res.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(req, copy)).catch(() => {});
        }
        return res;
      })
      .catch(async () => {
        const cached = await caches.match(req, { ignoreSearch: isNav });
        if (cached) return cached;
        if (isNav) {
          return (await caches.match("./index.html")) || (await caches.match("./"));
        }
        return new Response("", { status: 503, statusText: "Offline" });
      })
  );
});
