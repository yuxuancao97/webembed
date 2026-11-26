import test from "node:test";
import assert from "node:assert/strict";
import {
  resolveUrl, normalizeUrl, upgrade, layout, knownRefusal, hostOf, storedBytes, formatBytes, DEFAULT_WIDTH,
} from "../public/core.js";

/* ---------- addresses ---------- */

test("plain addresses get https and stay as typed", () => {
  assert.equal(normalizeUrl("example.com"), "https://example.com/");
  assert.equal(normalizeUrl("  https://trykanali.com/  "), "https://trykanali.com/");
  assert.equal(normalizeUrl("//example.com/a"), "https://example.com/a");
  assert.equal(resolveUrl("example.com/x?y=1").kind, null);
});

test("bad input is refused with a readable message", () => {
  assert.throws(() => resolveUrl(""), /Enter a web address/);
  assert.throws(() => resolveUrl("hello"), /doesn't look like/);
  assert.throws(() => resolveUrl("ftp://example.com"), /Only web addresses/);
  assert.throws(() => resolveUrl("javascript:alert(1)"), /Only web addresses/);
  assert.throws(() => resolveUrl("http://example.com"), /https/);
  assert.throws(() => resolveUrl("mailto:a@b.com"), /Only web addresses/);
  // The plain-http preview may embed http pages.
  assert.equal(normalizeUrl("http://example.com", "http:"), "http://example.com/");
});

test("intranet hosts and ports are accepted when written out", () => {
  assert.equal(normalizeUrl("https://intranet/dash"), "https://intranet/dash");
  assert.equal(normalizeUrl("grafana:3000/d/x"), "https://grafana:3000/d/x");
  assert.equal(normalizeUrl("localhost:8443"), "https://localhost:8443/");
  assert.equal(normalizeUrl("example.com:8443/a"), "https://example.com:8443/a");
});

test("pasted iframe embed codes use their src, options and all", () => {
  const r = resolveUrl('<iframe width="560" src="https://www.youtube.com/embed/abc?si=x&amp;start=1" frameborder="0"></iframe>');
  assert.equal(r.kind, "YouTube video");
  assert.equal(r.url, "https://www.youtube.com/embed/abc?si=x&start=1");
});

test("addresses that already are embeds keep their options", () => {
  for (const url of [
    "https://www.youtube.com/embed/abc?autoplay=1&mute=1&loop=1",
    "https://www.youtube-nocookie.com/embed/abc?controls=0",
    "https://player.vimeo.com/video/1?autoplay=1&muted=1",
    "https://www.loom.com/embed/abc?hide_owner=true&t=12",
    "https://open.spotify.com/embed/track/4uLU6hMCjMI75M1A2tKUQC?theme=0",
    "https://codepen.io/someone/embed/abcXYZ?default-tab=css,result&theme-id=dark",
    "https://docs.google.com/presentation/d/e/2PACX-1/embed?start=true&loop=true&delayms=3000",
    "https://docs.google.com/presentation/d/1AbC/preview?rm=minimal",
    "https://www.figma.com/embed?embed_host=share&url=https%3A%2F%2Fwww.figma.com%2Fdesign%2Fx",
    "https://embed.figma.com/design/x?embed-host=share",
  ]) {
    assert.equal(normalizeUrl(url), url, url);
  }
});

test("resolving twice gives the same address as resolving once", () => {
  for (const raw of [
    "youtu.be/dQw4w9WgXcQ?t=90", "https://www.youtube.com/playlist?list=PL1", "https://vimeo.com/1/abc123",
    "https://www.loom.com/share/abc", "https://www.figma.com/proto/AbC/x", "https://open.spotify.com/album/1",
    "https://codepen.io/a/pen/b", "https://docs.google.com/presentation/d/1/edit#slide=1",
    "https://docs.google.com/presentation/d/e/2PACX/pub?start=false&loop=false&delayms=3000",
    "https://docs.google.com/forms/d/e/1/viewform?usp=pp_url&entry.1=x", "https://drive.google.com/file/d/1/view?resourcekey=0-x",
    "example.com/a?b=1#c",
  ]) {
    const once = normalizeUrl(raw);
    assert.equal(normalizeUrl(once), once, raw);
  }
});

test("YouTube links become the player", () => {
  assert.equal(normalizeUrl("https://www.youtube.com/watch?v=dQw4w9WgXcQ"), "https://www.youtube.com/embed/dQw4w9WgXcQ?rel=0");
  assert.equal(normalizeUrl("https://youtu.be/dQw4w9WgXcQ?t=90"), "https://www.youtube.com/embed/dQw4w9WgXcQ?start=90&rel=0");
  assert.equal(normalizeUrl("https://m.youtube.com/watch?v=abc&t=1m30s"), "https://www.youtube.com/embed/abc?start=90&rel=0");
  assert.equal(normalizeUrl("https://www.youtube.com/shorts/abc"), "https://www.youtube.com/embed/abc?rel=0");
  assert.equal(normalizeUrl("https://www.youtube.com/live/abc"), "https://www.youtube.com/embed/abc?rel=0");
  assert.equal(normalizeUrl("https://www.youtube.com/playlist?list=PL1"), "https://www.youtube.com/embed/videoseries?list=PL1&rel=0");
  assert.equal(normalizeUrl("https://www.youtube.com/watch?v=abc&list=PL1"), "https://www.youtube.com/embed/abc?list=PL1&rel=0");
  // Not a video: left alone (and flagged as refusing elsewhere).
  assert.equal(normalizeUrl("https://www.youtube.com/"), "https://www.youtube.com/");
});

test("Vimeo links become the player, unlisted hashes kept", () => {
  assert.equal(normalizeUrl("https://vimeo.com/76979871"), "https://player.vimeo.com/video/76979871");
  assert.equal(normalizeUrl("https://vimeo.com/76979871/af1b2c3d4e"), "https://player.vimeo.com/video/76979871?h=af1b2c3d4e");
  assert.equal(resolveUrl("https://player.vimeo.com/video/1").kind, "Vimeo video");
});

test("Loom, Figma, Spotify and CodePen links become their embeds", () => {
  assert.equal(normalizeUrl("https://www.loom.com/share/0281766fa2d04bb788eaf19e65135184"), "https://www.loom.com/embed/0281766fa2d04bb788eaf19e65135184");
  const fig = resolveUrl("https://www.figma.com/design/AbC123/My-file?node-id=1-2");
  assert.equal(fig.kind, "Figma file");
  assert.equal(new URL(fig.url).searchParams.get("url"), "https://www.figma.com/design/AbC123/My-file?node-id=1-2");
  assert.equal(resolveUrl("https://www.figma.com/proto/AbC123/x").kind, "Figma prototype");
  assert.equal(normalizeUrl("https://open.spotify.com/intl-de/track/4uLU6hMCjMI75M1A2tKUQC?si=1"), "https://open.spotify.com/embed/track/4uLU6hMCjMI75M1A2tKUQC");
  assert.equal(normalizeUrl("https://codepen.io/someone/pen/abcXYZ"), "https://codepen.io/someone/embed/abcXYZ?default-tab=result");
});

test("Google Docs, Slides, Sheets, Forms and Drive files become previews", () => {
  assert.equal(normalizeUrl("https://docs.google.com/presentation/d/1AbC/edit#slide=id.p"), "https://docs.google.com/presentation/d/1AbC/preview");
  assert.equal(normalizeUrl("https://docs.google.com/document/d/1AbC/edit"), "https://docs.google.com/document/d/1AbC/preview");
  assert.equal(normalizeUrl("https://docs.google.com/spreadsheets/d/1AbC/edit#gid=0"), "https://docs.google.com/spreadsheets/d/1AbC/preview");
  assert.equal(normalizeUrl("https://docs.google.com/presentation/d/e/2PACX-1/pub?start=false&delayms=3000"), "https://docs.google.com/presentation/d/e/2PACX-1/embed?start=false&delayms=3000");
  assert.equal(normalizeUrl("https://docs.google.com/forms/d/e/1FAI/viewform?usp=sf_link"), "https://docs.google.com/forms/d/e/1FAI/viewform?usp=sf_link&embedded=true");
  assert.equal(normalizeUrl("https://drive.google.com/file/d/1AbC/view"), "https://drive.google.com/file/d/1AbC/preview");
  assert.equal(normalizeUrl("https://drive.google.com/file/d/1AbC/view?resourcekey=0-x"), "https://drive.google.com/file/d/1AbC/preview?resourcekey=0-x");
});

test("hostOf drops www", () => {
  assert.equal(hostOf("https://www.example.com/a"), "example.com");
  assert.equal(hostOf("not a url"), "not a url");
});

/* ---------- sites known to refuse ---------- */

test("known refusals are flagged, their embed paths are not", () => {
  assert.match(knownRefusal("https://github.com/anthropics"), /doesn't allow/);
  assert.ok(knownRefusal("https://www.google.com/search?q=x"));
  assert.ok(knownRefusal("https://www.youtube.com/"));
  assert.equal(knownRefusal("https://www.youtube.com/embed/abc"), null);
  assert.ok(knownRefusal("https://docs.google.com/document/d/1/edit"));
  assert.equal(knownRefusal("https://docs.google.com/document/d/1/preview"), null);
  assert.equal(knownRefusal("https://docs.google.com/presentation/d/e/2PACX/embed"), null);
  assert.equal(knownRefusal("https://drive.google.com/file/d/1/preview"), null);
  assert.equal(knownRefusal("https://trykanali.com/"), null);
  assert.equal(knownRefusal("https://en.wikipedia.org/wiki/Cat"), null);
  // Embed addresses those sites hand out
  for (const ok of [
    "https://www.google.com/maps/embed?pb=1", "https://calendar.google.com/calendar/embed?src=x",
    "https://www.facebook.com/plugins/video.php?href=x", "https://www.instagram.com/p/C1/embed",
    "https://www.bing.com/maps/embed?h=400", "https://docs.google.com/viewer?url=x&embedded=true",
    "https://www.tiktok.com/embed/v2/1", "https://miro.com/app/live-embed/uX/", "https://www.openstreetmap.org/export/embed.html?bbox=1",
    "https://www.google.com/maps/d/embed?mid=1abc", "https://www.google.com/maps?q=Paris&output=embed",
    "https://vimeo.com/showcase/123/embed", "https://www.tiktok.com/player/v1/7000",
    "https://www.instagram.com/p/C1/embed/captioned/", "https://www.youtube.com/embed/videoseries?list=PL1",
  ]) assert.equal(knownRefusal(ok), null, ok);
  // Ordinary pages on those hosts are still flagged
  for (const no of ["https://www.google.com/maps/place/Paris", "https://vimeo.com/channels/staffpicks", "https://www.instagram.com/p/C1/"]) {
    assert.ok(knownRefusal(no), no);
  }
  // Subdomains aren't assumed to share the parent's headers.
  assert.equal(knownRefusal("https://pages.github.com/"), null);
});

test("every converted address passes the refusal check", () => {
  for (const raw of [
    "https://www.youtube.com/watch?v=abc", "https://vimeo.com/1", "https://docs.google.com/document/d/1/edit",
    "https://docs.google.com/presentation/d/e/2PACX/pub", "https://docs.google.com/forms/d/e/1/viewform",
    "https://drive.google.com/file/d/1/view",
  ]) {
    assert.equal(knownRefusal(normalizeUrl(raw)), null, raw);
  }
});

/* ---------- saved state ---------- */

test("decks saved by earlier versions load the same way", () => {
  // Saved as zoom 1 (fill the box) -> Box width
  assert.deepEqual(upgrade({ mode: "url", url: "https://a.com/", zoom: 1 }, 640), { mode: "url", url: "https://a.com/", width: 0 });
  // Saved as zoom 0.5 at a 640 px box -> laid out 1280 wide
  assert.deepEqual(upgrade({ mode: "url", url: "https://a.com/", zoom: 0.5 }, 640), { mode: "url", url: "https://a.com/", width: 1280 });
  // No zoom at all
  assert.equal(upgrade({ mode: "html", html: "<p>", name: "x" }, 640).width, 0);
  // Current shapes pass through untouched
  const url = { mode: "url", url: "https://a.com/", width: 0 };
  const html = { mode: "html", html: "<p>", name: "x", width: 1280 };
  assert.equal(upgrade(url, 640), url);
  assert.equal(upgrade(html, 640), html);
  // Junk reads as empty
  for (const junk of [null, undefined, "x", 5, {}, { mode: "pdf" }]) assert.equal(upgrade(junk, 640), null);
});

test("the default page width is in the list", () => {
  assert.equal(DEFAULT_WIDTH, 1280);
});

/* ---------- layout ---------- */

test("box width fills the stage unscaled", () => {
  assert.equal(layout(0, 640, 332, 640, 360), null);
});

test("the page keeps the box's shape in both views", () => {
  // Slideshow: stage is the whole box
  const show = layout(1280, 640, 360, 640, 360);
  assert.deepEqual(show, { width: 1280, height: 720, scale: 0.5, x: 0, y: 0 });
  // Normal view: a 28 px strip under the stage
  const edit = layout(1280, 640, 332, 640, 360);
  assert.equal(edit.width, 1280);
  assert.equal(edit.height, 720); // same layout as the slideshow
  assert.ok(Math.abs(edit.scale - 332 / 720) < 1e-9);
  assert.equal(edit.y, 0);
  assert.ok(edit.x > 0); // centred, narrow gaps at the sides
  // A huge slideshow box scales up, same layout
  const big = layout(1280, 1920, 1080, 1920, 1080);
  assert.equal(big.height, 720);
  assert.equal(big.scale, 1.5);
});

test("layout guards against an unmeasured box", () => {
  assert.equal(layout(1280, 0, 0, 0, 0), null);
});

/* ---------- sizes ---------- */

test("stored size counts the JSON escaping", () => {
  assert.equal(storedBytes("ab"), 4);
  assert.equal(storedBytes('"'), 4);
  assert.equal(formatBytes(500), "500 B");
  assert.equal(formatBytes(1536), "1.5 KB");
  assert.equal(formatBytes(20 * 1024), "20 KB");
  assert.equal(formatBytes(1.5 * 1024 * 1024), "1.5 MB");
});
