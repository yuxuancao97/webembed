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
// site offers for embedding. Each returns { url, kind } or null. An address
// that already is an embed is kept as it is, with its options.
const PLAYERS = [
  // YouTube
  (u, host) => {
    if (host === "youtube-nocookie.com" || (host === "youtube.com" && u.pathname.startsWith("/embed/"))) {
      return { url: u.href, kind: u.searchParams.has("list") && /videoseries/.test(u.pathname) ? "YouTube playlist" : "YouTube video" };
    }
    if (host !== "youtube.com" && host !== "youtu.be") return null;
    const p = u.pathname;
    let id = null;
    if (host === "youtu.be") id = p.slice(1).split("/")[0];
    else if (p === "/watch") id = u.searchParams.get("v");
    else if (/^\/(shorts|live|v)\/[^/]+/.test(p)) id = p.split("/")[2];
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
    if (host === "player.vimeo.com") return { url: u.href, kind: "Vimeo video" };
    if (host !== "vimeo.com") return null;
    const m = u.pathname.match(/^\/(?:video\/)?(\d+)(?:\/([0-9a-f]+))?\/?$/);
    if (!m) return null;
    const e = new URL("https://player.vimeo.com/video/" + m[1]);
    const h = m[2] || u.searchParams.get("h");
    if (h) e.searchParams.set("h", h);
    return { url: e.href, kind: "Vimeo video" };
  },
  // Loom
  (u, host) => {
    if (host !== "loom.com") return null;
    if (u.pathname.startsWith("/embed/")) return { url: u.href, kind: "Loom video" };
    const m = u.pathname.match(/^\/share\/([0-9a-z]+)/i);
    return m ? { url: "https://www.loom.com/embed/" + m[1], kind: "Loom video" } : null;
  },
  // Figma files, prototypes, boards and slides
  (u, host) => {
    if (host !== "figma.com" && host !== "embed.figma.com") return null;
    if (host === "embed.figma.com" || u.pathname === "/embed") return { url: u.href, kind: "Figma file" };
    if (!/^\/(file|design|proto|board|slides|deck)\//.test(u.pathname)) return null;
    const e = new URL("https://www.figma.com/embed");
    e.searchParams.set("embed_host", "webembed");
    e.searchParams.set("url", u.href);
    return { url: e.href, kind: /^\/proto\//.test(u.pathname) ? "Figma prototype" : "Figma file" };
  },
  // Google Docs, Sheets, Slides and Forms shared by link, and Drive files.
  // The query is kept: links to some files need their resourcekey.
  (u, host) => {
    if (host === "drive.google.com") {
      const m = u.pathname.match(/^\/file\/d\/([^/]+)/);
      if (!m) return null;
      const e = new URL(`https://drive.google.com/file/d/${m[1]}/preview`);
      e.search = u.search;
      return { url: e.href, kind: "Google Drive file" };
    }
    if (host !== "docs.google.com") return null;
    const m = u.pathname.match(/^\/(document|presentation|spreadsheets|forms)\/d\/(e\/)?([^/]+)\/?([^/]*)/);
    if (!m) return null;
    const [, type, published, id, view] = m;
    const kind = { document: "Google Doc", presentation: "Google Slides", spreadsheets: "Google Sheet", forms: "Google Form" }[type];
    const base = `https://docs.google.com/${type}/d/${published || ""}${id}/`;
    let e;
    if (type === "forms") {
      e = new URL(base + "viewform" + u.search);
      e.searchParams.set("embedded", "true");
    } else if (published) {
      // "Publish to the web": Slides embeds from /embed, the rest as published.
      e = new URL(type === "presentation" && view !== "embed" ? base + "embed" + u.search : u.href);
    } else if (["preview", "embed", "htmlview"].includes(view)) {
      e = new URL(u.href);
    } else {
      e = new URL(base + "preview" + u.search);
    }
    e.hash = "";
    return { url: e.href, kind };
  },
  // Spotify
  (u, host) => {
    if (host !== "open.spotify.com") return null;
    const t = "(track|album|playlist|episode|show|artist)";
    if (new RegExp(`^/embed/${t}/`).test(u.pathname)) return { url: u.href, kind: "Spotify " + u.pathname.split("/")[2] };
    const m = u.pathname.match(new RegExp(`^/(?:intl-[a-z-]+/)?${t}/([0-9a-z]+)`, "i"));
    return m ? { url: `https://open.spotify.com/embed/${m[1]}/${m[2]}`, kind: "Spotify " + m[1] } : null;
  },
  // CodePen
  (u, host) => {
    if (host !== "codepen.io") return null;
    if (/^\/[^/]+\/embed\//.test(u.pathname)) return { url: u.href, kind: "CodePen" };
    const m = u.pathname.match(/^\/([^/]+)\/(?:pen|full|details|debug)\/([^/]+)/);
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
  const typedScheme = /^[a-z][a-z0-9+.-]*:\/\//i.test(s) || /^[a-z][a-z0-9+.-]*:(?!\d)/i.test(s);
  if (!typedScheme) s = "https://" + s;
  let u;
  try { u = new URL(s); } catch { throw new Error("That doesn't look like a web address."); }
  if (u.protocol !== "https:" && u.protocol !== "http:") throw new Error("Only web addresses (https://) can be embedded.");
  // A single word typed on its own is a typo, not an intranet host.
  if (!typedScheme && !u.hostname.includes(".") && !u.port && u.hostname !== "localhost") {
    throw new Error("That doesn't look like a web address.");
  }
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
// looks like any other page to the add-in (it still fires "load"). Each host
// here answered with X-Frame-Options or CSP frame-ancestors refusing other
// sites (checked November 2026). Only ordinary pages were checked, so any
// address that looks like one made for embedding is let through: a wrong
// entry hides a page that works, while a missed one only shows a blank box.
// [host, other paths that DO embed]
const REFUSES = [
  ["google.com", null],
  ["mail.google.com", null],
  ["calendar.google.com", null],
  ["docs.google.com", /^\/((document|presentation|spreadsheets|forms)\/d\/(e\/[^/]+\/(pub|pubhtml|viewform)|[^/]+\/(preview|htmlview|viewform))|viewer)/],
  ["drive.google.com", /^\/file\/d\/[^/]+\/preview/],
  ["github.com", null],
  ["facebook.com", null],
  ["instagram.com", null],
  ["x.com", null],
  ["twitter.com", null],
  ["reddit.com", null],
  ["notion.so", null],
  ["chatgpt.com", null],
  ["youtube.com", null],
  ["vimeo.com", null],
  ["apple.com", null],
  ["bbc.com", null],
  ["bbc.co.uk", null],
  ["miro.com", null],
  ["tiktok.com", null],
  ["dropbox.com", null],
  ["netflix.com", null],
  ["bing.com", null],
  ["duckduckgo.com", null],
  ["openstreetmap.org", null],
];

// A path segment like "embed", "live-embed", "embed.html", "player" or
// "plugins", or an output=embed query.
const EMBED_PATH = /(^|\/)([^/]*embed[^/]*|player|plugins)(\/|$)/i;
const looksLikeEmbed = (u) => EMBED_PATH.test(u.pathname) || u.searchParams.get("output") === "embed";

// Returns a reason when the site is known to refuse embedding, else null.
export function knownRefusal(url) {
  let u;
  try { u = new URL(url); } catch { return null; }
  if (looksLikeEmbed(u)) return null;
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
