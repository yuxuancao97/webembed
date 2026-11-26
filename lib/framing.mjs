// Reads X-Frame-Options and the CSP frame-ancestors directive, which decide
// whether a browser will show a page inside a frame on another site.
// Does a CSP source expression (https://host, https://*.host, host:port) match origin?
export function sourceMatches(src, origin) {
  if (!origin) return false;
  let o;
  try { o = new URL(origin); } catch { return false; }
  const m = src.match(/^(?:(https?):\/\/)?(\*\.)?([^/:]+)(?::(\d+|\*))?\/?$/);
  if (!m) return false;
  const [, scheme, wild, host, port] = m;
  if (scheme && scheme + ":" !== o.protocol) return false;
  if (wild ? !o.hostname.endsWith("." + host) : o.hostname !== host) return false;
  const dflt = (p) => (p === "http:" ? "80" : "443");
  const oport = o.port || dflt(o.protocol);
  if (port === "*") return true;
  return oport === (port || dflt(o.protocol));
}

const REFUSED = "This site doesn't allow its pages to be shown inside other apps.";

export function verdictFrom(headers, finalUrl, origin) {
  const xfo = (headers.get("x-frame-options") || "").toLowerCase().trim();
  const csp = headers.get("content-security-policy") || "";
  const fa = csp.split(";").map((d) => d.trim()).find((d) => /^frame-ancestors\b/i.test(d));

  // When frame-ancestors is present, browsers ignore X-Frame-Options.
  if (fa) {
    const sources = fa.split(/\s+/).slice(1).map((s) => s.toLowerCase());
    if (sources.includes("*") || sources.includes("https:")) {
      return { embeddable: true, reason: "The site allows embedding." };
    }
    if (sources.some((s) => sourceMatches(s, origin))) {
      return { embeddable: true, reason: "The site allows embedding here." };
    }
    if (sources.length === 0 || sources.includes("'none'")) {
      return { embeddable: false, reason: REFUSED, detail: "CSP frame-ancestors" + (sources.length ? " " + sources.join(" ") : "") };
    }
    return { embeddable: false, reason: REFUSED, detail: "CSP frame-ancestors " + sources.join(" ") };
  }
  if (xfo === "deny" || xfo === "sameorigin") return { embeddable: false, reason: REFUSED, detail: "X-Frame-Options " + xfo.toUpperCase() };
  return { embeddable: true, reason: "The site doesn't restrict embedding.", finalUrl };
}

