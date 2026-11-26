// WebEmbed: logic with no DOM or Office dependency, shared by the add-in page
// (embed.js) and the tests (test/*.test.mjs).

// Office keeps add-in settings in the document and limits their size
// (documented as 2 MB per add-in). Stay well under it.
export const MAX_INLINE_BYTES = 1_500_000;

// New embeds lay pages out at laptop width. With "Box width" (0) a page is
// laid out at the box's size in pixels, which is much wider in the
// slideshow than in Normal view, so the audience could see another layout.
export const DEFAULT_WIDTH = 1280;
export const WIDTHS = [0, 1024, 1280, 1440, 1920];

/* ---------------- saved state ---------------- */

// What a deck stores for one embed:
//   { mode: "url",  url,  width }
//   { mode: "html", html, name, width }
// Older versions stored a zoom factor instead of a page width.
export function upgrade(s, viewportWidth) {
  if (!s || typeof s !== "object") return null;
  if (s.mode !== "url" && s.mode !== "html") return null;
  if (s.width == null) {
    const z = Number(s.zoom) || 1;
    s = { ...s, width: z === 1 ? 0 : Math.round(viewportWidth / z) };
    delete s.zoom;
  }
  return s;
}

/* ---------------- layout ---------------- */

// Where the page goes inside the stage. The page is laid out at `width` CSS px
// with the box's shape, then scaled to fit the stage and centred. The shape
// comes from the whole box, so Normal view (where a strip under the stage
// takes some height) and the slideshow lay the page out the same.
// Returns null for "Box width": the page fills the stage unscaled.
export function layout(width, stageW, stageH, boxW, boxH) {
  const w = Number(width) || 0;
  if (!w || !stageW || !stageH || !boxW || !boxH) return null;
  const h = Math.round(w * boxH / boxW);
  const scale = Math.min(stageW / w, stageH / h);
  return {
    width: w,
    height: h,
    scale,
    x: (stageW - w * scale) / 2,
    y: (stageH - h * scale) / 2,
  };
}

/* ---------------- addresses ---------------- */

export const hostOf = (url) => {
  try { return new URL(url).hostname.replace(/^www\./, ""); } catch { return String(url); }
};

// "90", "90s", "1m30s", "1h2m3s" -> seconds
function seconds(t) {
  if (!t) return 0;
  if (/^\d+$/.test(t)) return Number(t);
  const m = String(t).match(/^(?:(\d+)h)?(?:(\d+)m)?(?:(\d+)s)?$/);
  return m ? (Number(m[1] || 0) * 3600 + Number(m[2] || 0) * 60 + Number(m[3] || 0)) : 0;
}

// Links people copy from a site's address bar, turned into the address the
// site offers for embedding. Each returns { url, kind } or null.
const PLAYERS = [
  // YouTube
  (u, host) => {
    if (host !== "youtube.com" && host !== "youtu.be" && host !== "youtube-nocookie.com") return null;
    const p = u.pathname;
    let id = null;
    if (host === "youtu.be") id = p.slice(1).split("/")[0];
    else if (p === "/watch") id = u.searchParams.get("v");
    else if (/^\/(shorts|live|embed|v)\/[^/]+/.test(p)) id = p.split("/")[2];
    const list = u.searchParams.get("list");
    if (!id && p === "/playlist" && list) id = "videoseries";
    if (!id) return null;
    const e = new URL("https://www.youtube.com/embed/" + encodeURIComponent(id));
    const start = seconds(u.searchParams.get("t") || u.searchParams.get("start"));
    if (start) e.searchParams.set("start", String(start));
    if (list) e.searchParams.set("list", list);
    e.searchParams.set("rel", "0");
    return { url: e.href, kind: id === "videoseries" ? "YouTube playlist" : "YouTube video" };
  },
  // Vimeo, including unlisted links (vimeo.com/123/abcdef)
  (u, host) => {
    if (host !== "vimeo.com") return null;
    const m = u.pathname.match(/^\/(?:video\/)?(\d+)(?:\/([0-9a-f]+))?/);
    if (!m) return null;
    const e = new URL("https://player.vimeo.com/video/" + m[1]);
    const h = m[2] || u.searchParams.get("h");
    if (h) e.searchParams.set("h", h);
    return { url: e.href, kind: "Vimeo video" };
  },
  (u, host) => (host === "player.vimeo.com" ? { url: u.href, kind: "Vimeo video" } : null),
  // Loom
  (u, host) => {
    const m = host === "loom.com" && u.pathname.match(/^\/(?:share|embed)\/([0-9a-z]+)/i);
    return m ? { url: "https://www.loom.com/embed/" + m[1], kind: "Loom video" } : null;
  },
  // Figma files, prototypes, boards and slides
  (u, host) => {
    if (host !== "figma.com") return null;
    if (u.pathname === "/embed") return { url: u.href, kind: "Figma file" };
    if (!/^\/(file|design|proto|board|slides|deck)\//.test(u.pathname)) return null;
    const e = new URL("https://www.figma.com/embed");
    e.searchParams.set("embed_host", "webembed");
    e.searchParams.set("url", u.href);
    return { url: e.href, kind: /^\/proto\//.test(u.pathname) ? "Figma prototype" : "Figma file" };
  },
  // Google Docs, Sheets and Slides shared by link, and Drive files
  (u, host) => {
    if (host === "drive.google.com") {
      const m = u.pathname.match(/^\/file\/d\/([^/]+)/);
      return m ? { url: `https://drive.google.com/file/d/${m[1]}/preview`, kind: "Google Drive file" } : null;
    }
    if (host !== "docs.google.com") return null;
    const m = u.pathname.match(/^\/(document|presentation|spreadsheets|forms)\/d\/(e\/)?([^/]+)/);
    if (!m) return null;
    const [, type, published, id] = m;
    const kind = { document: "Google Doc", presentation: "Google Slides", spreadsheets: "Google Sheet", forms: "Google Form" }[type];
    if (type === "forms") {
      const e = new URL(`https://docs.google.com/forms/d/${published || ""}${id}/viewform`);
      e.searchParams.set("embedded", "true");
      return { url: e.href, kind };
    }
    // "Publish to the web" links already embed; Slides wants /embed.
    if (published) {
      if (type === "presentation") return { url: `https://docs.google.com/presentation/d/e/${id}/embed`, kind };
      return { url: u.href, kind };
    }
    return { url: `https://docs.google.com/${type}/d/${id}/preview`, kind };
  },
  // Spotify
  (u, host) => {
    if (host !== "open.spotify.com") return null;
    const m = u.pathname.match(/^\/(?:intl-[a-z-]+\/)?(?:embed\/)?(track|album|playlist|episode|show|artist)\/([0-9a-z]+)/i);
    return m ? { url: `https://open.spotify.com/embed/${m[1]}/${m[2]}`, kind: "Spotify " + m[1] } : null;
  },
  // CodePen
  (u, host) => {
    const m = host === "codepen.io" && u.pathname.match(/^\/([^/]+)\/(?:pen|full|details|embed|debug)\/([^/]+)/);
    if (!m) return null;
    const e = new URL(`https://codepen.io/${m[1]}/embed/${m[2]}`);
    e.searchParams.set("default-tab", "result");
    return { url: e.href, kind: "CodePen" };
  },
];

// Turns what someone typed or pasted into an address to embed.
// pageProtocol: the add-in page's own protocol ("https:" inside PowerPoint).
export function resolveUrl(raw, pageProtocol = "https:") {
  let s = String(raw || "").trim();
  if (!s) throw new Error("Enter a web address.");
  // A pasted <iframe src="..."> embed code
  const tag = s.match(/^<iframe\b[^>]*\bsrc\s*=\s*["']([^"']+)["']/i);
  if (tag) s = tag[1].replace(/&amp;/g, "&");
  if (s.startsWith("//")) s = "https:" + s;
  if (!/^[a-z][a-z0-9+.-]*:/i.test(s)) s = "https://" + s;
  let u;
  try { u = new URL(s); } catch { throw new Error("That doesn't look like a web address."); }
  if (u.protocol !== "https:" && u.protocol !== "http:") throw new Error("Only web addresses (https://) can be embedded.");
  if (!u.hostname.includes(".") && u.hostname !== "localhost") throw new Error("That doesn't look like a web address.");
  if (u.protocol === "http:" && pageProtocol === "https:") {
    throw new Error("PowerPoint only shows secure pages. Use the https:// address.");
  }
  const host = u.hostname.replace(/^(www|m)\./, "");
  for (const p of PLAYERS) {
    const r = p(u, host);
    if (r) return r;
  }
  return { url: u.href, kind: null };
}

export const normalizeUrl = (raw, pageProtocol) => resolveUrl(raw, pageProtocol).url;

/* ---------------- sites known to refuse embedding ---------------- */

// The hosted copy has no server to read a site's headers, and a refused frame
// looks like any other page to the add-in (it still fires "load"). These sites
// were checked and refuse to be shown inside another site.
// [host, paths that DO embed]
const REFUSES = [
  ["google.com", null],
  ["mail.google.com", null],
  ["calendar.google.com", null],
  ["docs.google.com", /^\/(document|presentation|spreadsheets|forms)\/d\/(e\/[^/]+\/(pub|pubhtml|embed|viewform)|[^/]+\/(preview|embed|htmlview|viewform))/],
  ["drive.google.com", /^\/file\/d\/[^/]+\/preview/],
  ["github.com", null],
  ["gist.github.com", null],
  ["facebook.com", null],
  ["instagram.com", null],
  ["x.com", null],
  ["twitter.com", null],
  ["linkedin.com", null],
  ["reddit.com", null],
  ["notion.so", null],
  ["chatgpt.com", null],
  ["youtube.com", /^\/embed\//],
  ["vimeo.com", null],
  ["apple.com", null],
  ["outlook.live.com", null],
  ["bbc.com", null],
  ["bbc.co.uk", null],
  ["miro.com", /^\/app\/live-embed\//],
  ["tiktok.com", /^\/embed\//],
  ["dropbox.com", null],
  ["netflix.com", null],
  ["bing.com", null],
  ["duckduckgo.com", null],
  ["openstreetmap.org", /^\/export\/embed\.html/],
];

// Returns a reason when the site is known to refuse embedding, else null.
export function knownRefusal(url) {
  let u;
  try { u = new URL(url); } catch { return null; }
  const host = u.hostname.replace(/^www\./, "");
  for (const [h, allowed] of REFUSES) {
    if (host !== h) continue;
    if (allowed && allowed.test(u.pathname)) return null;
    return "This site doesn't allow its pages to be shown inside other apps.";
  }
  return null;
}

/* ---------------- sizes ---------------- */

// What is actually stored: the JSON-escaped string.
export const storedBytes = (s) => new TextEncoder().encode(JSON.stringify(s)).length;

export function formatBytes(n) {
  if (n < 1024) return n + " B";
  const kb = n / 1024;
  if (kb < 1024) return (kb < 10 ? kb.toFixed(1) : Math.round(kb)) + " KB";
  return (kb / 1024).toFixed(1) + " MB";
}
