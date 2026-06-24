#!/usr/bin/env python3
"""
capture_source.py — Open a source URL, locate the exact supporting phrase(s),
draw a red box around them, and save a screenshot for the RIGHT column of the
底稿. Cross-node text matching + whitespace-insensitive search make it robust to
markup. If a phrase is not found, it is reported (box=null) so the caller can
fall back / pick a better phrase.

Headless by default. For login-gated / anti-bot pages (微信公众号, 小红书…),
reuse your real logged-in Chrome:
    1) start Chrome with  --remote-debugging-port=9222   (or enable it via the
       web-access skill), then
    2) pass  --cdp http://localhost:9222

Usage:
  python capture_source.py --url URL --out shot.png \
      --highlight "5,427个" --highlight "占全球总量的45%" \
      [--title "标题"] [--cdp http://localhost:9222] [--full]

Prints JSON: {"url","out","matched":[...],"unmatched":[...],"ok":bool}
"""
import argparse, base64, json, os, sys
from playwright.sync_api import sync_playwright

HIGHLIGHT_JS = r"""
(targets) => {
  const norm = s => (s||'').replace(/\s+/g,'');
  const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT, null);
  const nodes = [];
  let n;
  while (n = walker.nextNode()) {
    const v = n.nodeValue;
    if (!v || !v.trim()) continue;
    const pe = n.parentElement;
    if (!pe) continue;
    const st = getComputedStyle(pe);
    if (st.display === 'none' || st.visibility === 'hidden') continue;
    if (['SCRIPT','STYLE','NOSCRIPT'].includes(pe.tagName)) continue;
    nodes.push(n);
  }
  // global non-space concat with index map
  let g = '';
  const map = [];
  for (const node of nodes) {
    const raw = node.nodeValue;
    for (let i = 0; i < raw.length; i++) {
      if (!/\s/.test(raw[i])) { g += raw[i]; map.push([node, i]); }
    }
  }
  const out = [];
  for (const t of targets) {
    const tt = norm(t);
    if (!tt) { out.push({t, box:null}); continue; }
    const pos = g.indexOf(tt);
    if (pos < 0) { out.push({t, box:null}); continue; }
    const [sn, so] = map[pos];
    const [en, eo] = map[pos + tt.length - 1];
    const range = document.createRange();
    try { range.setStart(sn, so); range.setEnd(en, eo + 1); }
    catch(e){ out.push({t, box:null}); continue; }
    const rects = [...range.getClientRects()];
    if (!rects.length) { out.push({t, box:null}); continue; }
    let L=1e9,T=1e9,R=-1e9,B=-1e9;
    for (const r of rects) {
      const d = document.createElement('div');
      d.style.cssText = 'position:absolute;left:'+(r.left+scrollX)+'px;top:'+
        (r.top+scrollY)+'px;width:'+r.width+'px;height:'+r.height+
        'px;border:2.5px solid #e60000;background:rgba(255,229,0,.30);'+
        'z-index:2147483647;pointer-events:none;border-radius:2px;'+
        'box-sizing:border-box;';
      d.className = '__wp_hl';
      document.body.appendChild(d);
      L=Math.min(L,r.left+scrollX); T=Math.min(T,r.top+scrollY);
      R=Math.max(R,r.right+scrollX); B=Math.max(B,r.bottom+scrollY);
    }
    out.push({t, box:{left:L,top:T,right:R,bottom:B}});
  }
  return {out, pageW: document.documentElement.scrollWidth,
          pageH: document.documentElement.scrollHeight, dpr: devicePixelRatio};
}
"""

CONTEXT_ABOVE = 1500   # if highlight is within this from top, include from y=0 (keeps title)
PAD_TOP = 360
PAD_BOTTOM = 260
MAX_H = 5000           # cap crop height (page px) — generous so long pages aren't cut
CROP_W = 1180
DPR = 3                # device scale factor: higher = sharper screenshots


def capture(url, highlights, out, cdp=None, full=False, width=1200,
            timeout=35000):
    with sync_playwright() as pw:
        if cdp:
            browser = pw.chromium.connect_over_cdp(cdp)
            ctx = browser.contexts[0] if browser.contexts else browser.new_context()
            page = ctx.new_page()
        else:
            browser = pw.chromium.launch()
            ctx = browser.new_context(
                viewport={"width": width, "height": 1000},
                device_scale_factor=DPR,
                user_agent=("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                            "AppleWebKit/537.36 (KHTML, like Gecko) "
                            "Chrome/124.0 Safari/537.36"))
            page = ctx.new_page()
        info = {"url": url, "out": os.path.abspath(out),
                "matched": [], "unmatched": [], "ok": False}
        tmp = None
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=timeout)
            try:
                page.wait_for_load_state("networkidle", timeout=6000)
            except Exception:
                pass
            page.wait_for_timeout(1200)
            res = page.evaluate(HIGHLIGHT_JS, highlights)
            dpr = res["dpr"] or 2
            boxes = [r["box"] for r in res["out"] if r["box"]]
            for r in res["out"]:
                (info["matched"] if r["box"] else info["unmatched"]).append(r["t"])
            # neutralize Playwright's "waiting for fonts to load" hang on
            # ad-heavy pages (blocked web fonts never resolve document.fonts.ready)
            try:
                page.evaluate(
                    "()=>{try{Object.defineProperty(document,'fonts',"
                    "{configurable:true,value:{ready:Promise.resolve(),"
                    "status:'loaded',check:()=>true,load:()=>Promise.resolve(),"
                    "forEach:()=>{},values:()=>[],addEventListener:()=>{},"
                    "removeEventListener:()=>{}}});}catch(e){}}")
            except Exception:
                pass
            # Screenshot ONLY the needed region via clip (CSS px, page coords).
            # This keeps the image small + sharp even at dpr3, avoids the huge
            # full-page bitmap (PIL decompression-bomb) and the "waiting for
            # fonts" full-page hang.
            page_w = page.evaluate("()=>document.documentElement.scrollWidth")
            page_h = page.evaluate("()=>document.documentElement.scrollHeight")
            w = min(page_w, CROP_W)
            if full or not boxes:
                y0, h = 0, min(page_h, MAX_H)
            else:
                top = min(b["top"] for b in boxes)
                bot = max(b["bottom"] for b in boxes)
                y0 = 0 if top < CONTEXT_ABOVE else max(0, top - PAD_TOP)
                y1 = min(bot + PAD_BOTTOM, page_h)
                if y1 - y0 > MAX_H:
                    y0 = max(0, top - PAD_TOP)
                    y1 = min(y0 + MAX_H, page_h)
                h = max(60, y1 - y0)
            # Capture the region via CDP Page.captureScreenshot: a raw capture
            # that does NOT wait for "stability", so ad-heavy / infinite-scroll
            # pages (whose repaints make Playwright's page.screenshot hang) work.
            # clip is CSS px (page coords); scale=dpr gives a crisp image;
            # captureBeyondViewport lets us grab regions below the fold.
            cdp = page.context.new_cdp_session(page)
            shot = cdp.send("Page.captureScreenshot", {
                "format": "png",
                "captureBeyondViewport": True,
                "clip": {"x": 0.0, "y": float(y0), "width": float(w),
                         "height": float(h), "scale": float(DPR)}})
            with open(out, "wb") as fh:
                fh.write(base64.b64decode(shot["data"]))
            info["ok"] = bool(boxes) or full
        except Exception as e:
            info["error"] = str(e)
        finally:
            if tmp and os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except Exception:
                    pass
            try:
                if not cdp:
                    browser.close()
                else:
                    page.close()
            except Exception:
                pass
        return info


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--url", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--highlight", action="append", default=[],
                    help="exact supporting phrase (repeatable)")
    ap.add_argument("--title")
    ap.add_argument("--cdp", help="reuse Chrome via CDP, e.g. http://localhost:9222")
    ap.add_argument("--full", action="store_true", help="full page, no box-crop")
    a = ap.parse_args()
    info = capture(a.url, a.highlight, a.out, cdp=a.cdp, full=a.full)
    if a.title:
        info["title"] = a.title
    print(json.dumps(info, ensure_ascii=False))


if __name__ == "__main__":
    main()
