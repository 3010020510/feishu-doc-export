// 飞书文档导出 - Feishu Doc Export v0.4.0
// 点击工具栏图标：直接导出 Word (.docx)，图片内嵌，打开就能看到
// 右键工具栏图标：选择 Word / Markdown / HTML / 复制 Markdown
//
// 飞书文档是虚拟滚动（流加载）：DOM 里只有当前可见的块。
// 导出时自动逐屏滚动、等图片加载、逐块收集、按位置去重合并，滚到底再拼装。
// 图片由扩展后台带登录态跨域下载（host_permissions），这是图片能下全的关键：
// 页面内 fetch 会被图片 CDN 的跨域策略挡住。
// Markdown 打包 zip 含 images/，HTML 内嵌 base64，Word 生成真正的 .docx 内嵌图片。
// 全部转换在本机完成，不上传文档内容，离线可用。

const MENU_ITEMS = [
  { id: "export-word", title: "导出 Word (.docx，图片内嵌)" },
  { id: "export-md", title: "导出 Markdown (.zip，含图片)" },
  { id: "export-html", title: "导出 HTML (.html，图片内嵌)" },
  { id: "copy-md", title: "复制 Markdown 到剪贴板" }
];

chrome.runtime.onInstalled.addListener(() => {
  chrome.contextMenus.removeAll(() => {
    for (const item of MENU_ITEMS) {
      chrome.contextMenus.create({
        id: item.id,
        title: item.title,
        contexts: ["action"]
      });
    }
  });
});

chrome.action.onClicked.addListener((tab) => {
  runExport(tab, "word");
});

chrome.contextMenus.onClicked.addListener((info, tab) => {
  const map = {
    "export-word": "word",
    "export-md": "md",
    "export-html": "html",
    "copy-md": "copy"
  };
  const format = map[info.menuItemId];
  if (format && tab) runExport(tab, format);
});

async function runExport(tab, format) {
  if (!tab || typeof tab.id !== "number") return;
  flashBadge(tab.id, "…", "#3370ff", 0);
  try {
    const results = await chrome.scripting.executeScript({
      target: { tabId: tab.id },
      func: exportInPage,
      args: [format]
    });
    const result = results && results[0] && results[0].result;
    flashBadge(tab.id, result && result.ok ? "✓" : "!",
      result && result.ok ? "#0a7d42" : "#d92d20", 3000);
  } catch (err) {
    flashBadge(tab.id, "!", "#d92d20", 3000);
  }
}

function flashBadge(tabId, text, color, clearAfterMs) {
  chrome.action.setBadgeText({ tabId, text });
  chrome.action.setBadgeBackgroundColor({ tabId, color });
  if (clearAfterMs > 0) {
    setTimeout(() => chrome.action.setBadgeText({ tabId, text: "" }), clearAfterMs);
  }
}

// ---------- 后台下载图片（跨域，带登录态） ----------
chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (!msg || msg.type !== "fetchImages" || !Array.isArray(msg.urls)) return;
  (async () => {
    const results = [];
    for (const src of msg.urls) {
      results.push(await fetchImageInBackground(src));
    }
    sendResponse({ results });
  })();
  return true;
});

async function fetchImageInBackground(src) {
  for (const credentials of ["include", "omit"]) {
    try {
      const resp = await fetch(src, { credentials });
      if (!resp.ok) continue;
      const mime = (resp.headers.get("content-type") || "").split(";")[0].trim();
      if (mime && !mime.startsWith("image/")) continue;
      const buffer = await resp.arrayBuffer();
      if (!buffer.byteLength) continue;
      return { src, ok: true, mime, base64: bytesToBase64(new Uint8Array(buffer)) };
    } catch (e) {
      // 换一种 credentials 再试
    }
  }
  return { src, ok: false };
}

function bytesToBase64(bytes) {
  let binary = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}

// 以下函数会被注入到当前页面执行，必须自包含，不能引用外部变量。
async function exportInPage(format) {
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

  const overlay = document.createElement("div");
  overlay.textContent = "飞书文档导出：正在读取全文…";
  overlay.style.cssText =
    "position:fixed;top:18px;left:50%;transform:translateX(-50%);z-index:2147483647;" +
    "background:#1f2329;color:#fff;font-size:14px;padding:10px 18px;border-radius:999px;" +
    "box-shadow:0 6px 24px rgba(0,0,0,.25);font-family:-apple-system,'PingFang SC','Microsoft YaHei',sans-serif";
  document.body.appendChild(overlay);
  const progress = (msg) => { overlay.textContent = "飞书文档导出：" + msg; };

  try {
    return await run();
  } catch (err) {
    progress("导出失败：" + (err && err.message ? err.message : err));
    await sleep(2800);
    return { ok: false, error: String(err) };
  } finally {
    setTimeout(() => overlay.remove(), 600);
  }

  async function run() {
    const root = pickRoot();
    let title = cleanTitle(document.title);
    if (isGenericTitle(title)) {
      title = titleFromDom() || title;
    }
    const scroller = pickScroller(root);
    const startTop = scroller.scrollTop;

    const blocks = new Map();
    // blob: 图片在块卸载后会被飞书回收，必须在滚动经过时立即读取缓存
    const imageCache = new Map();
    const harvest = async () => {
      harvestBlocks(root, scroller, blocks);
      await cacheLocalImages(root, imageCache);
    };

    progress("正在逐屏加载全文，请勿操作页面…");
    scroller.scrollTop = 0;
    await sleep(700);
    await waitForImages(root);
    await harvest();

    let lastHeight = scroller.scrollHeight;
    let stableRounds = 0;
    for (let i = 0; i < 800; i++) {
      const maxTop = scroller.scrollHeight - scroller.clientHeight;
      if (scroller.scrollTop >= maxTop - 2) {
        await sleep(650);
        await waitForImages(root);
        await harvest();
        if (scroller.scrollHeight === lastHeight) {
          stableRounds++;
          if (stableRounds >= 2) break;
        } else {
          stableRounds = 0;
          lastHeight = scroller.scrollHeight;
        }
        scroller.scrollTop = scroller.scrollHeight;
        await sleep(650);
        await waitForImages(root);
        await harvest();
      } else {
        scroller.scrollTop = Math.min(
          maxTop,
          scroller.scrollTop + Math.max(280, scroller.clientHeight * 0.55)
        );
        await sleep(500);
        await waitForImages(root);
        await harvest();
      }
      progress("已收集 " + blocks.size + " 段，继续加载…");
    }
    await harvest();
    scroller.scrollTop = startTop;

    const ordered = [...blocks.values()].sort((a, b) => a.y - b.y);
    if (!ordered.length) return { ok: false, title, error: "no-content" };

    if (isGenericTitle(title)) {
      const heading = ordered.find((b) => b.struct && b.struct.type === "heading" &&
        (b.struct.runs || []).some((r) => (r.text || "").trim()));
      if (heading) {
        title = cleanTitle(heading.struct.runs.map((r) => r.text || "").join(""));
      }
    }

    // 清掉开头混入的重复标题与「12月19日修改」类元信息行（各格式统一）
    const filtered = ordered.filter((b, idx) => {
      if (idx >= 5 || !b.struct) return true;
      if (b.struct.type !== "heading" && b.struct.type !== "paragraph") return true;
      const text = (b.struct.runs || []).map((r) => r.text || "").join("").trim();
      return !(text === title ||
        /^\d{1,2}月\d{1,2}日\s*(修改|创建|更新)?$/.test(text) ||
        /^(修改于|创建于|最后编辑|编辑于|更新于)/.test(text));
    });
    ordered.length = 0;
    ordered.push(...filtered);

    let bodyMd = ordered.map((b) => b.md).filter(Boolean).join("\n\n");
    const bodyHtml = ordered.map((b) => b.html).filter(Boolean).join("\n");
    const firstLine = bodyMd.split("\n")[0].replace(/^#+\s*/, "").trim();
    if (firstLine !== title) bodyMd = "# " + title + "\n\n" + bodyMd;
    bodyMd += "\n";

    const imgSrcs = collectImageSrcs(ordered, bodyMd);
    const images = await downloadImages(imgSrcs, progress, imageCache);
    const failed = imgSrcs.length - images.size;
    const base = safeFilename(title);
    const style = "body{font-family:-apple-system,'PingFang SC','Microsoft YaHei',sans-serif;" +
      "line-height:1.75;color:#1f2329;max-width:820px;margin:40px auto;padding:0 24px}" +
      "img{max-width:100%;height:auto}table{border-collapse:collapse;width:100%}" +
      "th,td{border:1px solid #dee0e3;padding:6px 10px;text-align:left}" +
      "pre{background:#f5f6f7;padding:12px;border-radius:6px;overflow:auto}" +
      "code{background:#f5f6f7;padding:1px 5px;border-radius:4px}" +
      "blockquote{border-left:3px solid #dee0e3;margin-left:0;padding-left:14px;color:#646a73}";

    if (format === "copy") {
      await copyText(bodyMd);
      progress("Markdown 已复制（共 " + ordered.length + " 段）");
      await sleep(1200);
      return { ok: true, title, blocks: ordered.length, images: images.size, failed };
    }

    if (format === "html") {
      let html = bodyHtml;
      for (const [src, img] of images) {
        html = html.split(src).join("data:" + img.mime + ";base64," + img.base64);
      }
      const doc = "<!DOCTYPE html>\n<html lang=\"zh-CN\">\n<head>\n<meta charset=\"UTF-8\">\n" +
        "<title>" + escapeHtml(title) + "</title>\n<style>" + style + "</style>\n</head>\n<body>\n" +
        "<h1>" + escapeHtml(title) + "</h1>\n" + html + "\n</body>\n</html>\n";
      download(base + ".html", new Blob([doc], { type: "text/html;charset=utf-8" }));
    } else if (format === "md") {
      let md = bodyMd;
      const files = [];
      const usedNames = new Set();
      for (const [src, img] of images) {
        md = md.split("](" + src + ")").join("](images/" + img.name + ")");
        if (!usedNames.has(img.name)) {
          usedNames.add(img.name);
          files.push({ name: "images/" + img.name, bytes: img.bytes });
        }
      }
      files.unshift({ name: base + ".md", bytes: new TextEncoder().encode(md) });
      if (files.length === 1) {
        download(base + ".md", new Blob([md], { type: "text/markdown;charset=utf-8" }));
      } else {
        download(base + ".zip", new Blob([makeZip(files)], { type: "application/zip" }));
      }
    } else {
      const docx = buildDocx(title, ordered, images);
      download(base + ".docx", new Blob([docx], {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
      }));
    }

    progress("导出完成：共 " + ordered.length + " 段" +
      (images.size ? "，" + images.size + " 张图片已内嵌" : "") +
      (failed > 0 ? "，" + failed + " 张图片下载失败" : ""));
    await sleep(1800);
    return { ok: true, title, blocks: ordered.length, images: images.size, failed };
  }

  function collectImageSrcs(ordered, bodyMd) {
    const srcs = new Set();
    for (const m of bodyMd.matchAll(/!\[[^\]]*\]\((https?:[^)\s]+|blob:[^)\s]+|data:image\/[^)\s]+)\)/g)) srcs.add(m[1]);
    const walkRuns = (runs) => (runs || []).forEach((r) => { if (r.imgSrc) srcs.add(r.imgSrc); });
    for (const b of ordered) {
      const s = b.struct;
      if (!s) continue;
      if (s.type === "image" && s.src) srcs.add(s.src);
      walkRuns(s.runs);
      (s.items || []).forEach((it) => walkRuns(it.runs));
      (s.rows || []).forEach((row) => row.forEach((cell) =>
        walkRuns(cell.runs || cell)));
    }
    return [...srcs].filter((src) => /^(https?:|blob:|data:image\/)/.test(src));
  }

  async function downloadImages(srcs, progress, cache) {
    const images = new Map();
    if (!srcs.length) return images;
    const byPath = new Map();
    for (const src of srcs) {
      const key = src.split("?")[0];
      if (!byPath.has(key)) byPath.set(key, src);
    }
    const uniqueSrcs = [...byPath.values()];
    // blob:/data: 图片只存在于当前页面内存里，必须在页面内读取；
    // https 图片走扩展后台跨域下载
    const remoteSrcs = uniqueSrcs.filter((s) => /^https?:/.test(s));
    progress("正在下载 " + uniqueSrcs.length + " 张图片…");
    let results = [];
    try {
      const resp = await chrome.runtime.sendMessage({
        type: "fetchImages",
        urls: remoteSrcs
      });
      results = (resp && resp.results) || [];
    } catch (e) {
      results = [];
    }
    const got = new Map();
    if (cache) for (const [src, r] of cache) got.set(src, r);
    for (const r of results.filter((r) => r.ok)) got.set(r.src, r);
    for (const src of uniqueSrcs) {
      if (!got.has(src)) {
        const r = await fetchImageInPage(src);
        if (r) got.set(src, r);
      }
    }
    let index = 0;
    const byPathData = new Map();
    for (const [key, src] of byPath) {
      const r = got.get(src);
      if (!r) continue;
      index++;
      const ext = extFromMime(r.mime) || extFromUrl(src) || "png";
      byPathData.set(key, {
        name: "img-" + String(index).padStart(3, "0") + "." + ext,
        ext,
        mime: r.mime || "image/" + (ext === "jpg" ? "jpeg" : ext),
        base64: r.base64,
        bytes: base64ToBytes(r.base64)
      });
    }
    for (const src of srcs) {
      const data = byPathData.get(src.split("?")[0]);
      if (data) images.set(src, data);
    }
    return images;
  }

  async function fetchImageInPage(src) {
    try {
      const controller = new AbortController();
      const timer = setTimeout(() => controller.abort(), 20000);
      const resp = await fetch(src, { credentials: "include", signal: controller.signal });
      clearTimeout(timer);
      if (!resp.ok) return null;
      const mime = (resp.headers.get("content-type") || "").split(";")[0].trim();
      if (mime && !mime.startsWith("image/")) return null;
      const buffer = await resp.arrayBuffer();
      if (!buffer.byteLength) return null;
      return { src, ok: true, mime, base64: bytesToBase64Local(new Uint8Array(buffer)) };
    } catch (e) {
      return null;
    }
  }

  function bytesToBase64Local(bytes) {
    let binary = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(binary);
  }

  function base64ToBytes(base64) {
    const binary = atob(base64);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
    return bytes;
  }

  function extFromMime(mime) {
    const map = {
      "image/png": "png", "image/jpeg": "jpg", "image/gif": "gif",
      "image/webp": "webp", "image/svg+xml": "svg", "image/bmp": "bmp"
    };
    return map[mime] || "";
  }

  function extFromUrl(url) {
    const m = url.split("?")[0].match(/\.(png|jpe?g|gif|webp|svg|bmp)$/i);
    return m ? m[1].toLowerCase().replace("jpeg", "jpg") : "";
  }

  // 清掉飞书页面里的不可见字符：零宽字符、图标字体私有区字符、控制字符。
  // 这些字符导出后在 Word/Markdown 开头会显示为乱码方块。
  function cleanText(s) {
    return String(s || "")
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, "")
      .replace(/[\u200B-\u200F\uFEFF\u00AD\u061C\u180E]/g, "")
      // 不可见格式字符（飞书标题里实测有 U+2063/U+202C/U+2061 等，
      // 会导致文件名被截断、开头显示乱码）
      .replace(/[\u202A-\u202E\u2060-\u2064\u2066-\u206F]/g, "")
      .replace(/[\uFFF0-\uFFFF]/g, "")
      .replace(/[\uE000-\uF8FF]/g, "");
  }

  function isGenericTitle(title) {
    return !title || ["飞书云文档", "飞书文档", "飞书", "Lark Docs", "Lark",
      "文档", "无标题文档", "无标题", "Untitled"].includes(title.trim());
  }

  function titleFromDom() {
    const selectors = [
      "h1", "[class*='docx-title']", "[class*='doc-title']",
      "[class*='title-text']", "[data-block-type='heading1']"
    ];
    for (const sel of selectors) {
      for (const el of document.querySelectorAll(sel)) {
        const text = cleanTitle(el.innerText || el.textContent || "");
        if (text && text.length <= 80 && !isGenericTitle(text)) return text;
      }
    }
    return "";
  }

  async function cacheLocalImages(root, cache) {
    const imgs = [...root.querySelectorAll("img")].filter((img) => {
      const src = img.currentSrc || img.src || "";
      return /^(blob:|data:image\/)/.test(src) && !cache.has(src);
    });
    for (const img of imgs) {
      const src = img.currentSrc || img.src;
      const r = await fetchImageInPage(src);
      if (r) cache.set(src, r);
    }
  }

  function cleanTitle(raw) {
    return cleanText(raw || "飞书文档")
      .replace(/\s*[-|·—]\s*(飞书云文档|飞书文档|飞书|Lark Docs|Lark).*$/i, "")
      .replace(/\s+/g, " ")
      .replace(/^[\s_\-·|—~～=+#*]+/, "")
      .replace(/[\s_\-·|—~～=+#*]+$/, "")
      .trim() || "飞书文档";
  }

  function safeFilename(name) {
    const cleaned = cleanText(name)
      .replace(/[\\/:*?"<>|]/g, " ")
      .replace(/_+/g, " ")
      .replace(/\s+/g, " ")
      .replace(/^[\s._\-·—~～=+#*]+/, "")
      .replace(/[\s._\-·—~～=+#*]+$/, "")
      .slice(0, 50)
      .replace(/[\s._\-·—~～=+#*]+$/, "")
      .trim();
    return cleaned || "飞书文档";
  }

  function escapeHtml(s) {
    return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  }

  function absUrl(url) {
    try { return new URL(url, location.href).href; } catch (e) { return url || ""; }
  }

  function pickRoot() {
    const selectors = [
      ".docx-page", ".doc-content", ".docx-content",
      "[class*='docx-page']", "[class*='doc-content']",
      "main article", "article", "main", "[role='main']"
    ];
    let best = null;
    let bestScore = 0;
    for (const sel of selectors) {
      document.querySelectorAll(sel).forEach((el) => {
        const len = (el.innerText || "").trim().length;
        const bonus = /docx|doc-content/.test(el.className || "") ? 2 : 1;
        if (len > 50 && len * bonus > bestScore) { best = el; bestScore = len * bonus; }
      });
      if (best && bestScore > 500) break;
    }
    return best || document.body;
  }

  function pickScroller(root) {
    let el = root;
    while (el && el !== document.body) {
      const style = getComputedStyle(el);
      if (/(auto|scroll)/.test(style.overflowY) &&
          el.scrollHeight > el.clientHeight + 50) return el;
      el = el.parentElement;
    }
    const candidates = [...document.querySelectorAll("div,main,section")]
      .filter((d) => d.contains(root) && d.scrollHeight > d.clientHeight + 200 &&
        /(auto|scroll)/.test(getComputedStyle(d).overflowY))
      .sort((a, b) => b.scrollHeight - a.scrollHeight);
    return candidates[0] || document.scrollingElement || document.documentElement;
  }

  async function waitForImages(root) {
    const pending = [...root.querySelectorAll("img")].filter((img) => {
      const r = img.getBoundingClientRect();
      return r.bottom > 0 && r.top < window.innerHeight && !img.complete;
    });
    if (!pending.length) return;
    await Promise.race([
      Promise.all(pending.map((img) => new Promise((res) => {
        img.addEventListener("load", res, { once: true });
        img.addEventListener("error", res, { once: true });
      }))),
      sleep(1000)
    ]);
  }

  function harvestBlocks(root, scroller, blocks) {
    const scrollerRect = scroller === document.scrollingElement
      ? { top: 0 } : scroller.getBoundingClientRect();
    for (const el of collectBlockElements(root)) {
      const rect = el.getBoundingClientRect();
      if (rect.height === 0 && el.tagName !== "IMG") continue;
      const y = rect.top - scrollerRect.top + scroller.scrollTop;
      const imgs = el.tagName === "IMG" ? [el] : [...el.querySelectorAll("img")];
      for (const img of imgs) {
        const r = img.getBoundingClientRect();
        img.dataset.exportW = String(img.naturalWidth || Math.round(r.width) || 0);
        img.dataset.exportH = String(img.naturalHeight || Math.round(r.height) || 0);
        img.dataset.exportSkip = (r.width > 0 && r.width < 32 && r.height < 32) ? "1" : "";
        const candidates = [img.getAttribute("data-src"), img.src, img.currentSrc]
          .filter(Boolean);
        const realSrc = candidates.find((s) => /^https?:/.test(s)) ||
          candidates[0] || "";
        if (realSrc) img.dataset.exportSrc = realSrc;
      }
      annotateStyles(el);
      const cleaned = cleanClone(el);
      const md = blockToMd(cleaned);
      const html = cleaned.outerHTML;
      const struct = blockToStruct(cleaned);
      if (!md.trim() && !/<img/i.test(html)) continue;
      // 过滤符号垃圾块：嵌入表格/图标区抓到的纯符号行（，×++f0 之类）
      const plain = cleanText(el.innerText || "").replace(/\s+/g, "");
      if (plain.length >= 8 && !/<img/i.test(html)) {
        const good = (plain.match(/[\p{L}\p{N}]/gu) || []).length;
        if (good / plain.length < 0.35) continue;
      }
      const hasRealImage = /!\[[^\]]*\]\((https?:|blob:|data:image\/)/.test(md);
      const score = md.length + (hasRealImage ? 100000 : 0);
      const blockId = el.getAttribute("data-block-id") || el.id || "";
      const fingerprint = blockId ||
        el.tagName + "|" + Math.round(y / 20) + "|" +
        (el.innerText || "").trim().slice(0, 120) + "|" +
        (imgs[0] ? (imgs[0].alt || "") : "");
      const existing = blocks.get(fingerprint);
      if (!existing || score > existing.score) {
        blocks.set(fingerprint, { y, md, html, struct, score });
      }
    }
  }

  function rgbToHex(rgb) {
    const m = String(rgb || "").match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)/);
    if (!m) return "";
    if (m[4] !== undefined && parseFloat(m[4]) === 0) return "";
    return [m[1], m[2], m[3]]
      .map((v) => Number(v).toString(16).padStart(2, "0")).join("").toUpperCase();
  }

  // 读取飞书实际渲染样式并打标记，克隆后据此还原到 Word/HTML
  function annotateStyles(el) {
    const nodes = [el, ...el.querySelectorAll("*")];
    for (const node of nodes) {
      if (node.nodeType !== Node.ELEMENT_NODE) continue;
      const cs = getComputedStyle(node);
      const color = rgbToHex(cs.color);
      if (color && color !== "1F2329" && color !== "000000") {
        node.dataset.exportColor = color;
      }
      const bg = rgbToHex(cs.backgroundColor);
      if (bg && bg !== "FFFFFF") node.dataset.exportBgColor = bg;
      if (cs.textDecorationLine && cs.textDecorationLine.includes("underline")) {
        node.dataset.exportUnderline = "1";
      }
      if (parseInt(cs.fontWeight, 10) >= 600) node.dataset.exportBold = "1";
      if (cs.fontStyle === "italic") node.dataset.exportItalic = "1";
      const fs = parseFloat(cs.fontSize);
      if (fs && Math.abs(fs - 16) >= 2 && !/^H[1-6]$/.test(node.tagName)) {
        node.dataset.exportSize = String(Math.round(fs * 0.75 * 2) / 2);
      }
      if (["TD", "TH"].includes(node.tagName) &&
          ["center", "right"].includes(cs.textAlign)) {
        node.dataset.exportAlign = cs.textAlign;
      }
    }
    const cs = getComputedStyle(el);
    if (["center", "right", "justify"].includes(cs.textAlign)) {
      el.dataset.exportAlign = cs.textAlign;
    }
    const bg = rgbToHex(cs.backgroundColor);
    const cls = el.getAttribute("class") || "";
    if ((bg && bg !== "FFFFFF" && ["DIV", "SECTION"].includes(el.tagName)) ||
        /callout|highlight-block/i.test(cls)) {
      el.dataset.exportCallout = bg || "F5F6F7";
    }
    if (el.tagName === "TABLE") {
      const firstRow = el.querySelector("tr");
      if (firstRow) {
        const widths = [...firstRow.querySelectorAll("th,td")]
          .map((c) => Math.round(c.getBoundingClientRect().width));
        if (widths.length && widths.every((w) => w > 0)) {
          el.dataset.exportColWidths = widths.join(",");
        }
      }
    }
  }

  function collectBlockElements(root) {
    const result = [];
    const blockTags = ["h1", "h2", "h3", "h4", "h5", "h6", "p", "ul", "ol",
      "table", "pre", "blockquote", "hr", "figure"];
    function walk(el) {
      for (const child of el.children) {
        const tag = child.tagName;
        const cls = child.getAttribute("class") || "";
        if (/heading[-_ ]?[1-6]/i.test(cls) || blockTags.includes(tag.toLowerCase())) {
          result.push(child);
        } else if (tag === "IMG") {
          result.push(child);
        } else if (["DIV", "SECTION", "ARTICLE", "MAIN"].includes(tag)) {
          const bg = getComputedStyle(child).backgroundImage || "";
          const bgMatch = bg.match(/url\(["']?((?:https?:|blob:)[^"')]+)["']?\)/);
          const rect = child.getBoundingClientRect();
          if (bgMatch && !child.querySelector("img") &&
              rect.width > 80 && rect.height > 80 &&
              !(child.innerText || "").trim()) {
            child.dataset.exportBg = bgMatch[1];
            result.push(child);
            continue;
          }
          const hasBlockChild = child.querySelector(
            blockTags.join(",") + ",div,section,article,img"
          );
          if (!hasBlockChild) {
            if ((child.innerText || "").trim() || child.querySelector("img")) {
              result.push(child);
            }
          } else {
            walk(child);
          }
        }
      }
    }
    walk(root);
    return result;
  }

  function cleanClone(el) {
    const clone = el.cloneNode(true);
    clone.querySelectorAll(
      "script,style,noscript,button,[role='toolbar'],[aria-hidden='true']"
    ).forEach((n) => n.remove());
    const fix = (node) => {
      if (!node.attributes) return;
      const keep = {};
      for (const attr of ["href", "src", "alt", "colspan", "rowspan",
                          "type", "checked", "aria-checked"]) {
        if (node.hasAttribute(attr)) keep[attr] = node.getAttribute(attr);
      }
      const cls = node.getAttribute("class") || "";
      const heading = cls.match(/heading[-_ ]?([1-6])/i);
      const ds = node.dataset || {};
      const preserved = {
        "data-export-src": ds.exportSrc,
        "data-export-w": ds.exportW,
        "data-export-h": ds.exportH,
        "data-export-skip": ds.exportSkip,
        "data-export-bg": ds.exportBg,
        "data-export-color": ds.exportColor,
        "data-export-bg-color": ds.exportBgColor,
        "data-export-underline": ds.exportUnderline,
        "data-export-bold": ds.exportBold,
        "data-export-italic": ds.exportItalic,
        "data-export-size": ds.exportSize,
        "data-export-align": ds.exportAlign,
        "data-export-callout": ds.exportCallout,
        "data-export-col-widths": ds.exportColWidths
      };
      [...node.attributes].forEach((a) => node.removeAttribute(a.name));
      for (const k in keep) node.setAttribute(k, keep[k]);
      if (heading) node.setAttribute("data-export-heading", heading[1]);
      for (const k in preserved) {
        if (preserved[k]) node.setAttribute(k, preserved[k]);
      }
      // HTML 导出直接带内联样式
      const inlineStyle = [];
      if (ds.exportColor) inlineStyle.push("color:#" + ds.exportColor);
      if (ds.exportBgColor) inlineStyle.push("background-color:#" + ds.exportBgColor);
      if (ds.exportAlign) inlineStyle.push("text-align:" + ds.exportAlign);
      if (ds.exportSize) inlineStyle.push("font-size:" + ds.exportSize + "pt");
      if (inlineStyle.length) node.setAttribute("style", inlineStyle.join(";"));
      if (node.tagName === "A" && keep.href) node.setAttribute("href", absUrl(keep.href));
      if (node.tagName === "IMG") {
        const src = ds.exportSrc || keep.src || "";
        if (src) node.setAttribute("src", absUrl(src));
      }
    };
    fix(clone);
    clone.querySelectorAll("*").forEach(fix);
    clone.querySelectorAll("img[data-export-skip='1']").forEach((n) => n.remove());
    return clone;
  }

  function inlineMd(node) {
    let out = "";
    node.childNodes.forEach((child) => {
      if (child.nodeType === Node.TEXT_NODE) {
        out += cleanText(child.textContent).replace(/\s+/g, " ");
        return;
      }
      if (child.nodeType !== Node.ELEMENT_NODE) return;
      const tag = child.tagName;
      const inner = () => inlineMd(child).trim();
      if (tag === "BR") out += "\n";
      else if (tag === "STRONG" || tag === "B") { const t = inner(); if (t) out += "**" + t + "**"; }
      else if (tag === "EM" || tag === "I") { const t = inner(); if (t) out += "*" + t + "*"; }
      else if (tag === "S" || tag === "DEL" || tag === "STRIKE") { const t = inner(); if (t) out += "~~" + t + "~~"; }
      else if (tag === "CODE") { const t = child.textContent.trim(); if (t) out += "`" + t + "`"; }
      else if (tag === "A") {
        const t = inner() || child.getAttribute("href") || "";
        const href = child.getAttribute("href") || "";
        out += href && t !== href ? "[" + t + "](" + href + ")" : t;
      } else if (tag === "IMG") {
        const src = child.getAttribute("src") || "";
        const alt = child.getAttribute("alt") || "图片";
        if (src && /^(https?:|blob:|data:image\/)/.test(src)) out += "![" + alt + "](" + src + ")";
      } else {
        out += inlineMd(child);
      }
    });
    return out;
  }

  function tableMd(table) {
    const rows = [];
    table.querySelectorAll("tr").forEach((tr) => {
      const cells = [];
      tr.querySelectorAll("th,td").forEach((cell) => {
        cells.push(inlineMd(cell).trim().replace(/\|/g, "\\|").replace(/\n+/g, " "));
      });
      if (cells.length) rows.push(cells);
    });
    if (!rows.length) return "";
    const width = Math.max(...rows.map((r) => r.length));
    const norm = rows.map((r) => {
      while (r.length < width) r.push("");
      return "| " + r.join(" | ") + " |";
    });
    const sep = "| " + Array(width).fill("---").join(" | ") + " |";
    return [norm[0], sep, ...norm.slice(1)].join("\n");
  }

  function listMd(list, depth) {
    const ordered = list.tagName === "OL";
    const lines = [];
    let index = 1;
    list.querySelectorAll(":scope > li").forEach((li) => {
      const clone = li.cloneNode(true);
      clone.querySelectorAll("ul,ol").forEach((n) => n.remove());
      const text = inlineMd(clone).trim().replace(/\n+/g, " ");
      const marker = ordered ? (index++) + ". " : "- ";
      lines.push("  ".repeat(depth) + marker + text);
      li.querySelectorAll(":scope > ul, :scope > ol").forEach((sub) => {
        lines.push(listMd(sub, depth + 1));
      });
    });
    return lines.join("\n");
  }

  function blockToMd(el) {
    const tag = el.tagName;
    const bg = el.getAttribute("data-export-bg");
    if (bg) return "![图片](" + bg + ")";
    const headingLevel = el.getAttribute("data-export-heading");
    if (/^H[1-6]$/.test(tag) || headingLevel) {
      const level = headingLevel ? Number(headingLevel) : Number(tag[1]);
      const t = inlineMd(el).trim();
      return t ? "#".repeat(Math.min(level, 6)) + " " + t : "";
    }
    if (tag === "UL" || tag === "OL") return listMd(el, 0);
    if (tag === "TABLE") return tableMd(el);
    if (tag === "PRE") {
      const t = el.textContent.replace(/\n+$/, "");
      return t.trim() ? "```\n" + t + "\n```" : "";
    }
    if (tag === "BLOCKQUOTE") {
      const t = inlineMd(el).trim();
      return t ? t.split("\n").map((l) => "> " + l).join("\n") : "";
    }
    if (tag === "HR") return "---";
    if (tag === "IMG") {
      const src = el.getAttribute("src") || "";
      return src && /^(https?:|blob:|data:image\/)/.test(src)
        ? "![" + (el.getAttribute("alt") || "图片") + "](" + src + ")" : "";
    }
    if (tag === "FIGURE") {
      const img = el.querySelector("img");
      const cap = el.querySelector("figcaption");
      let out = "";
      if (img && img.getAttribute("src")) {
        out = "![" + (img.getAttribute("alt") || "图片") + "](" + img.getAttribute("src") + ")";
      }
      if (cap && cap.textContent.trim()) out += (out ? "\n\n" : "") + cap.textContent.trim();
      return out;
    }
    return inlineMd(el).trim();
  }

  function fmtFromEl(el) {
    const fmt = {};
    if (!el || !el.getAttribute) return fmt;
    const color = el.getAttribute("data-export-color");
    const bg = el.getAttribute("data-export-bg-color");
    const size = el.getAttribute("data-export-size");
    if (color) fmt.color = color;
    if (bg) fmt.highlight = bg;
    if (size) fmt.sizePt = Number(size);
    if (el.getAttribute("data-export-underline")) fmt.underline = true;
    if (el.getAttribute("data-export-bold")) fmt.bold = true;
    if (el.getAttribute("data-export-italic")) fmt.italic = true;
    return fmt;
  }

  function inlineRuns(node, fmt) {
    fmt = fmt || {};
    const runs = [];
    node.childNodes.forEach((child) => {
      if (child.nodeType === Node.TEXT_NODE) {
        const text = cleanText(child.textContent).replace(/\s+/g, " ");
        if (text) runs.push(Object.assign({ text }, fmt));
        return;
      }
      if (child.nodeType !== Node.ELEMENT_NODE) return;
      const tag = child.tagName;
      if (tag === "BR") { runs.push({ text: "\n" }); return; }
      if (tag === "IMG") {
        const src = child.getAttribute("src") || "";
        if (src && /^(https?:|blob:|data:image\/)/.test(src)) {
          runs.push({
            imgSrc: src,
            alt: child.getAttribute("alt") || "图片",
            width: Number(child.getAttribute("data-export-w")) || 0,
            height: Number(child.getAttribute("data-export-h")) || 0
          });
        }
        return;
      }
      const next = Object.assign({}, fmt, fmtFromEl(child));
      if (tag === "STRONG" || tag === "B") next.bold = true;
      if (tag === "EM" || tag === "I") next.italic = true;
      if (tag === "S" || tag === "DEL" || tag === "STRIKE") next.strike = true;
      if (tag === "U") next.underline = true;
      if (tag === "CODE") next.code = true;
      if (tag === "A" && child.getAttribute("href")) next.link = child.getAttribute("href");
      runs.push(...inlineRuns(child, next));
    });
    return runs;
  }

  function listStruct(list, depth, items) {
    const ordered = list.tagName === "OL";
    let index = 1;
    list.querySelectorAll(":scope > li").forEach((li) => {
      const clone = li.cloneNode(true);
      clone.querySelectorAll("ul,ol").forEach((n) => n.remove());
      const checkbox = li.querySelector("input[type='checkbox']");
      const item = {
        runs: inlineRuns(clone, fmtFromEl(li)),
        ordered, depth, index: index++
      };
      if (checkbox) {
        item.checked = checkbox.hasAttribute("checked") ||
          checkbox.getAttribute("aria-checked") === "true";
      } else if (/todo|task/i.test(li.getAttribute("class") || "")) {
        item.checked = /checked|done|completed/i.test(li.getAttribute("class") || "");
      }
      items.push(item);
      li.querySelectorAll(":scope > ul, :scope > ol").forEach((sub) => {
        listStruct(sub, depth + 1, items);
      });
    });
    return items;
  }

  function blockToStruct(el) {
    const tag = el.tagName;
    const bg = el.getAttribute("data-export-bg");
    if (bg) return { type: "image", src: bg, alt: "图片", width: 0, height: 0 };
    const headingLevel = el.getAttribute("data-export-heading");
    if (/^H[1-6]$/.test(tag) || headingLevel) {
      return {
        type: "heading",
        level: headingLevel ? Number(headingLevel) : Number(tag[1]),
        align: el.getAttribute("data-export-align") || "",
        runs: inlineRuns(el, fmtFromEl(el))
      };
    }
    if (tag === "UL" || tag === "OL") {
      return { type: "list", items: listStruct(el, 0, []) };
    }
    if (tag === "TABLE") {
      const rows = [];
      el.querySelectorAll("tr").forEach((tr) => {
        const cells = [];
        tr.querySelectorAll("th,td").forEach((cell) => cells.push({
          runs: inlineRuns(cell, fmtFromEl(cell)),
          shading: cell.getAttribute("data-export-bg-color") || "",
          align: cell.getAttribute("data-export-align") || "",
          header: cell.tagName === "TH"
        }));
        if (cells.length) rows.push(cells);
      });
      const colWidths = (el.getAttribute("data-export-col-widths") || "")
        .split(",").map(Number).filter((w) => w > 0);
      return { type: "table", rows, colWidths };
    }
    if (tag === "PRE") return { type: "code", text: cleanText(el.textContent).replace(/\n+$/, "") };
    if (tag === "BLOCKQUOTE") {
      return { type: "quote", runs: inlineRuns(el, fmtFromEl(el)) };
    }
    if (tag === "HR") return { type: "hr" };
    if (tag === "IMG") {
      return {
        type: "image",
        src: el.getAttribute("src") || "",
        alt: el.getAttribute("alt") || "图片",
        width: Number(el.getAttribute("data-export-w")) || 0,
        height: Number(el.getAttribute("data-export-h")) || 0
      };
    }
    if (tag === "FIGURE") {
      const img = el.querySelector("img");
      const cap = el.querySelector("figcaption");
      return {
        type: "image",
        src: img ? (img.getAttribute("src") || "") : "",
        alt: img ? (img.getAttribute("alt") || "图片") : "图片",
        width: img ? (Number(img.getAttribute("data-export-w")) || 0) : 0,
        height: img ? (Number(img.getAttribute("data-export-h")) || 0) : 0,
        caption: cap ? cap.textContent.trim() : ""
      };
    }
    const callout = el.getAttribute("data-export-callout");
    if (callout) {
      return {
        type: "callout",
        shading: callout,
        align: el.getAttribute("data-export-align") || "",
        runs: inlineRuns(el, fmtFromEl(el))
      };
    }
    return {
      type: "paragraph",
      align: el.getAttribute("data-export-align") || "",
      runs: inlineRuns(el, fmtFromEl(el))
    };
  }

  function buildDocx(title, ordered, images) {
    const esc = (s) => cleanText(String(s))
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
    const rels = [];
    let relSeq = 0;
    const nextRel = () => "rId" + (++relSeq);
    rels.push({
      id: nextRel(),
      type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
      target: "styles.xml"
    });

    const mediaFiles = [];
    const imageRelByName = new Map();
    const imageRel = (img) => {
      if (!imageRelByName.has(img.name)) {
        const id = nextRel();
        imageRelByName.set(img.name, id);
        rels.push({
          id,
          type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
          target: "media/" + img.name
        });
        mediaFiles.push({ name: "word/media/" + img.name, bytes: img.bytes });
      }
      return imageRelByName.get(img.name);
    };
    const linkRelByUrl = new Map();
    const linkRel = (url) => {
      if (!linkRelByUrl.has(url)) {
        const id = nextRel();
        linkRelByUrl.set(url, id);
        rels.push({
          id,
          type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
          target: url,
          external: true
        });
      }
      return linkRelByUrl.get(url);
    };

    const EMU_PER_INCH = 914400;
    function imageDrawing(img, widthPx, heightPx, alt) {
      let cx = Math.round(6.2 * EMU_PER_INCH);
      let cy = Math.round(cx * 0.62);
      if (widthPx > 0 && heightPx > 0) {
        const widthInch = Math.min(6.2, widthPx / 96);
        cx = Math.round(widthInch * EMU_PER_INCH);
        cy = Math.round(cx * heightPx / widthPx);
      }
      const id = imageRel(img);
      return "<w:r><w:drawing>" +
        "<wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">" +
        "<wp:extent cx=\"" + cx + "\" cy=\"" + cy + "\"/>" +
        "<wp:docPr id=\"" + (mediaFiles.length + 1) + "\" name=\"" + esc(alt || "图片") + "\"/>" +
        "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">" +
        "<pic:pic><pic:nvPicPr><pic:cNvPr id=\"0\" name=\"" + esc(img.name) + "\"/><pic:cNvPicPr/></pic:nvPicPr>" +
        "<pic:blipFill><a:blip r:embed=\"" + id + "\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
        "<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"" + cx + "\" cy=\"" + cy + "\"/></a:xfrm>" +
        "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>" +
        "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";
    }

    function runXml(run) {
      if (run.imgSrc) {
        const img = images.get(run.imgSrc);
        if (!img) return "";
        return imageDrawing(img, run.width, run.height, run.alt);
      }
      if (!run.text) return "";
      const props = [];
      if (run.bold) props.push("<w:b/>");
      if (run.italic) props.push("<w:i/>");
      if (run.strike) props.push("<w:strike/>");
      if (run.underline) props.push("<w:u w:val=\"single\"/>");
      if (run.color) props.push("<w:color w:val=\"" + run.color + "\"/>");
      if (run.highlight) props.push("<w:shd w:fill=\"" + run.highlight + "\"/>");
      if (run.sizePt) props.push("<w:sz w:val=\"" + Math.round(run.sizePt * 2) + "\"/>");
      if (run.code) {
        props.push("<w:rFonts w:ascii=\"Consolas\" w:hAnsi=\"Consolas\"/>");
        props.push("<w:shd w:fill=\"F5F6F7\"/>");
      }
      if (run.link) {
        if (!run.color) props.push("<w:color w:val=\"245BDB\"/>");
        if (!run.underline) props.push("<w:u w:val=\"single\"/>");
      }
      const rPr = props.length ? "<w:rPr>" + props.join("") + "</w:rPr>" : "";
      const parts = run.text.split("\n").map((seg, i) =>
        (i > 0 ? "<w:br/>" : "") +
        (seg ? "<w:t xml:space=\"preserve\">" + esc(seg) + "</w:t>" : "")
      ).join("");
      const r = "<w:r>" + rPr + parts + "</w:r>";
      return run.link
        ? "<w:hyperlink r:id=\"" + linkRel(run.link) + "\">" + r + "</w:hyperlink>"
        : r;
    }

    const runsXml = (runs) => (runs || []).map(runXml).join("");
    const para = (inner, pPr) =>
      "<w:p>" + (pPr ? "<w:pPr>" + pPr + "</w:pPr>" : "") + inner + "</w:p>";
    const jcXml = (align) => {
      if (align === "center") return "<w:jc w:val=\"center\"/>";
      if (align === "right") return "<w:jc w:val=\"right\"/>";
      if (align === "justify") return "<w:jc w:val=\"both\"/>";
      return "";
    };

    const body = [];
    body.push(para(
      "<w:r><w:rPr><w:b/><w:sz w:val=\"44\"/></w:rPr>" +
      "<w:t xml:space=\"preserve\">" + esc(title) + "</w:t></w:r>",
      "<w:spacing w:after=\"240\"/>"
    ));

    let blockIndex = 0;
    for (const block of ordered) {
      blockIndex++;
      const s = block.struct;
      if (!s) continue;
      if (s.type === "heading") {
        const level = Math.min(Math.max(s.level || 1, 1), 6);
        const text = (s.runs || []).map((r) => r.text || "").join("").trim();
        if (text === title && blockIndex <= 5) continue;
        body.push(para(runsXml(s.runs),
          "<w:pStyle w:val=\"Heading" + level + "\"/><w:keepNext/>" + jcXml(s.align)));
      } else if (s.type === "callout") {
        const inner = runsXml(s.runs);
        if (inner) body.push(para(inner,
          "<w:shd w:fill=\"" + s.shading + "\"/>" +
          "<w:pBdr><w:left w:val=\"single\" w:sz=\"18\" w:space=\"8\" w:color=\"3370FF\"/></w:pBdr>" +
          "<w:ind w:left=\"240\" w:right=\"240\"/>" +
          "<w:spacing w:before=\"120\" w:after=\"160\" w:line=\"384\" w:lineRule=\"auto\"/>" +
          jcXml(s.align)));
      } else if (s.type === "paragraph") {
        const text = (s.runs || []).map((r) => r.text || "").join("").trim();
        // 开头几行常混入重复标题和「12月19日修改」这类元信息，跳过
        if (blockIndex <= 5 && (text === title ||
            /^\d{1,2}月\d{1,2}日\s*(修改|创建|更新)?$/.test(text) ||
            /^(修改于|创建于|最后编辑|编辑于|更新于)/.test(text))) continue;
        const inner = runsXml(s.runs);
        if (inner) body.push(para(inner,
          "<w:spacing w:after=\"120\" w:line=\"384\" w:lineRule=\"auto\"/>" +
          jcXml(s.align)));
      } else if (s.type === "quote") {
        const inner = runsXml(s.runs);
        if (inner) body.push(para(inner, "<w:ind w:left=\"420\"/><w:spacing w:after=\"120\"/>"));
      } else if (s.type === "code") {
        if (s.text && s.text.trim()) {
          body.push(para(
            "<w:r><w:rPr><w:rFonts w:ascii=\"Consolas\" w:hAnsi=\"Consolas\"/>" +
            "<w:sz w:val=\"20\"/></w:rPr>" +
            s.text.split("\n").map((line, i) =>
              (i > 0 ? "<w:br/>" : "") +
              "<w:t xml:space=\"preserve\">" + esc(line) + "</w:t>").join("") +
            "</w:r>",
            "<w:shd w:fill=\"F5F6F7\"/><w:spacing w:after=\"120\"/>"
          ));
        }
      } else if (s.type === "list") {
        for (const item of s.items || []) {
          const marker = item.checked !== undefined
            ? (item.checked ? "☑ " : "☐ ")
            : (item.ordered ? item.index + ". " : "• ");
          body.push(para(
            "<w:r><w:t xml:space=\"preserve\">" + marker + "</w:t></w:r>" +
            runsXml(item.runs),
            "<w:ind w:left=\"" + (420 + item.depth * 360) + "\" w:hanging=\"240\"/>" +
            "<w:spacing w:after=\"60\"/>"
          ));
        }
      } else if (s.type === "table") {
        const rowsXml = (s.rows || []).map((row, rowIdx) =>
          "<w:tr>" + row.map((cell) => {
            const cellRuns = cell.runs || cell;
            const shading = cell.shading ||
              (rowIdx === 0 ? "F5F6F7" : "");
            return "<w:tc><w:tcPr><w:tcBorders>" +
              ["top", "left", "bottom", "right"].map((side) =>
                "<w:" + side + " w:val=\"single\" w:sz=\"4\" w:color=\"DEE0E3\"/>").join("") +
              "</w:tcBorders>" +
              (shading ? "<w:shd w:fill=\"" + shading + "\"/>" : "") +
              "</w:tcPr>" +
              para(runsXml(cellRuns), jcXml(cell.align)) + "</w:tc>";
          }).join("") + "</w:tr>"
        ).join("");
        if (rowsXml) {
          let gridXml = "";
          if (s.colWidths && s.colWidths.length) {
            const totalPx = s.colWidths.reduce((a, b) => a + b, 0);
            const totalTwips = 9360;
            gridXml = "<w:tblGrid>" + s.colWidths.map((w) =>
              "<w:gridCol w:w=\"" +
              Math.max(360, Math.round(totalTwips * w / totalPx)) + "\"/>"
            ).join("") + "</w:tblGrid>";
          }
          body.push("<w:tbl><w:tblPr><w:tblW w:w=\"9360\" w:type=\"dxa\"/>" +
            "<w:tblLayout w:type=\"fixed\"/></w:tblPr>" +
            gridXml + rowsXml + "</w:tbl>");
          body.push(para(""));
        }
      } else if (s.type === "image") {
        const img = s.src ? images.get(s.src) : null;
        if (img) {
          body.push(para(imageDrawing(img, s.width, s.height, s.alt),
            "<w:jc w:val=\"center\"/><w:spacing w:after=\"120\"/>"));
          if (s.caption) {
            body.push(para(
              "<w:r><w:rPr><w:color w:val=\"646A73\"/><w:sz w:val=\"20\"/></w:rPr>" +
              "<w:t xml:space=\"preserve\">" + esc(s.caption) + "</w:t></w:r>",
              "<w:jc w:val=\"center\"/><w:spacing w:after=\"160\"/>"
            ));
          }
        } else if (s.src) {
          body.push(para(
            "<w:r><w:rPr><w:color w:val=\"646A73\"/></w:rPr>" +
            "<w:t xml:space=\"preserve\">[图片下载失败：" + esc(s.src) + "]</w:t></w:r>"
          ));
        }
      } else if (s.type === "hr") {
        body.push(para("",
          "<w:pBdr><w:bottom w:val=\"single\" w:sz=\"6\" w:color=\"DEE0E3\"/></w:pBdr>" +
          "<w:spacing w:after=\"160\"/>"));
      }
    }

    const documentXml =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" +
      "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
      "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
      "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
      "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">" +
      "<w:body>" + body.join("") +
      "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/>" +
      "<w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\"/></w:sectPr>" +
      "</w:body></w:document>";

    const headingStyles = [42, 36, 30, 27, 24, 24].map((sz, i) =>
      "<w:style w:type=\"paragraph\" w:styleId=\"Heading" + (i + 1) + "\">" +
      "<w:name w:val=\"heading " + (i + 1) + "\"/><w:basedOn w:val=\"Normal\"/>" +
      "<w:pPr><w:spacing w:before=\"" + (360 - i * 40) + "\" w:after=\"140\"/>" +
      "<w:outlineLvl w:val=\"" + i + "\"/></w:pPr>" +
      "<w:rPr><w:b/><w:sz w:val=\"" + sz + "\"/></w:rPr></w:style>"
    ).join("");
    const stylesXml =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" +
      "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
      "<w:docDefaults><w:rPrDefault><w:rPr>" +
      "<w:rFonts w:ascii=\"Microsoft YaHei\" w:hAnsi=\"Microsoft YaHei\" " +
      "w:eastAsia=\"Microsoft YaHei\"/><w:sz w:val=\"24\"/>" +
      "</w:rPr></w:rPrDefault></w:docDefaults>" +
      "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\">" +
      "<w:name w:val=\"Normal\"/></w:style>" +
      headingStyles +
      "</w:styles>";

    const contentTypes =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" +
      "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
      "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
      "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
      "<Default Extension=\"png\" ContentType=\"image/png\"/>" +
      "<Default Extension=\"jpg\" ContentType=\"image/jpeg\"/>" +
      "<Default Extension=\"gif\" ContentType=\"image/gif\"/>" +
      "<Default Extension=\"webp\" ContentType=\"image/webp\"/>" +
      "<Default Extension=\"bmp\" ContentType=\"image/bmp\"/>" +
      "<Default Extension=\"svg\" ContentType=\"image/svg+xml\"/>" +
      "<Override PartName=\"/word/document.xml\" " +
      "ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
      "<Override PartName=\"/word/styles.xml\" " +
      "ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>" +
      "</Types>";

    const rootRels =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" +
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
      "<Relationship Id=\"rId1\" " +
      "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" " +
      "Target=\"word/document.xml\"/></Relationships>";

    const documentRels =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" +
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
      rels.map((r) =>
        "<Relationship Id=\"" + r.id + "\" Type=\"" + r.type + "\" Target=\"" +
        esc(r.target) + "\"" + (r.external ? " TargetMode=\"External\"" : "") + "/>"
      ).join("") +
      "</Relationships>";

    const encoder = new TextEncoder();
    return makeZip([
      { name: "[Content_Types].xml", bytes: encoder.encode(contentTypes) },
      { name: "_rels/.rels", bytes: encoder.encode(rootRels) },
      { name: "word/document.xml", bytes: encoder.encode(documentXml) },
      { name: "word/styles.xml", bytes: encoder.encode(stylesXml) },
      { name: "word/_rels/document.xml.rels", bytes: encoder.encode(documentRels) },
      ...mediaFiles
    ]);
  }

  function makeZip(files) {
    const crcTable = makeZip.crcTable || (makeZip.crcTable = (() => {
      const table = new Int32Array(256);
      for (let n = 0; n < 256; n++) {
        let c = n;
        for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        table[n] = c;
      }
      return table;
    })());
    const crc32 = (bytes) => {
      let crc = -1;
      for (let i = 0; i < bytes.length; i++) {
        crc = (crc >>> 8) ^ crcTable[(crc ^ bytes[i]) & 0xff];
      }
      return (crc ^ -1) >>> 0;
    };

    const encoder = new TextEncoder();
    const chunks = [];
    const central = [];
    let offset = 0;
    const now = new Date();
    const dosTime = ((now.getHours() << 11) | (now.getMinutes() << 5) |
      Math.floor(now.getSeconds() / 2)) & 0xffff;
    const dosDate = (((now.getFullYear() - 1980) << 9) |
      ((now.getMonth() + 1) << 5) | now.getDate()) & 0xffff;

    for (const file of files) {
      const nameBytes = encoder.encode(file.name);
      const crc = crc32(file.bytes);
      const local = new DataView(new ArrayBuffer(30));
      local.setUint32(0, 0x04034b50, true);
      local.setUint16(4, 20, true);
      local.setUint16(6, 0x0800, true);
      local.setUint16(8, 0, true);
      local.setUint16(10, dosTime, true);
      local.setUint16(12, dosDate, true);
      local.setUint32(14, crc, true);
      local.setUint32(18, file.bytes.length, true);
      local.setUint32(22, file.bytes.length, true);
      local.setUint16(26, nameBytes.length, true);
      local.setUint16(28, 0, true);
      chunks.push(new Uint8Array(local.buffer), nameBytes, file.bytes);

      const cen = new DataView(new ArrayBuffer(46));
      cen.setUint32(0, 0x02014b50, true);
      cen.setUint16(4, 20, true);
      cen.setUint16(6, 20, true);
      cen.setUint16(8, 0x0800, true);
      cen.setUint16(10, 0, true);
      cen.setUint16(12, dosTime, true);
      cen.setUint16(14, dosDate, true);
      cen.setUint32(16, crc, true);
      cen.setUint32(20, file.bytes.length, true);
      cen.setUint32(24, file.bytes.length, true);
      cen.setUint16(28, nameBytes.length, true);
      cen.setUint32(42, offset, true);
      central.push(new Uint8Array(cen.buffer), nameBytes);

      offset += 30 + nameBytes.length + file.bytes.length;
    }

    const centralSize = central.reduce((s, c) => s + c.length, 0);
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true);
    end.setUint16(8, files.length, true);
    end.setUint16(10, files.length, true);
    end.setUint32(12, centralSize, true);
    end.setUint32(16, offset, true);

    const all = [...chunks, ...central, new Uint8Array(end.buffer)];
    const total = all.reduce((s, c) => s + c.length, 0);
    const out = new Uint8Array(total);
    let pos = 0;
    for (const c of all) { out.set(c, pos); pos += c.length; }
    return out;
  }

  function download(filename, blob) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
  }

  async function copyText(text) {
    try {
      await navigator.clipboard.writeText(text);
    } catch (e) {
      const ta = document.createElement("textarea");
      ta.value = text;
      ta.style.position = "fixed";
      ta.style.opacity = "0";
      document.body.appendChild(ta);
      ta.select();
      document.execCommand("copy");
      ta.remove();
    }
  }
}
