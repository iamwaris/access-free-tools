"""End-to-end browser test of the VBA 64-bit converter page.
Usage: python test/browser.py [base_url] [shots_dir]"""
import json, os, sys
from playwright.sync_api import sync_playwright

BASE = sys.argv[1] if len(sys.argv) > 1 else "http://localhost:8081"
SHOTS = sys.argv[2] if len(sys.argv) > 2 else os.path.join(os.environ.get("TEMP", "."), "v64-shots")
URL = BASE + "/tools/vba-64-bit-converter/"
os.makedirs(SHOTS, exist_ok=True)
LOCAL = "localhost" in BASE or "127.0.0.1" in BASE
results = []


def check(name, ok, extra=""):
    results.append(ok)
    print(("PASS " if ok else "FAIL ") + name + (" :: " + extra if extra else ""))


with sync_playwright() as p:
    browser = p.chromium.launch()
    ctx = browser.new_context(viewport={"width": 1440, "height": 900}, accept_downloads=True)
    ctx.grant_permissions(["clipboard-read", "clipboard-write"])
    if not LOCAL:
        ctx.route("**/tools/api.php", lambda route: route.abort())
    page = ctx.new_page()
    errors, posts, api_posts = [], [], []
    page.on("console", lambda m: errors.append(m.text) if m.type == "error" and "ERR_FAILED" not in m.text else None)
    page.on("pageerror", lambda e: errors.append(str(e)))
    page.on("request", lambda r: posts.append(r.url) if r.method != "GET" and r.url.startswith(BASE) and not r.url.endswith("/tools/api.php") else None)
    page.on("request", lambda r: api_posts.append(r.post_data or "") if r.method == "POST" and r.url.endswith("/tools/api.php") else None)

    page.goto(URL, wait_until="networkidle")
    check("page loads, app ready", page.locator("#v64-app.is-ready").count() == 1)
    check("one h1", page.locator("h1").count() == 1, page.locator("h1").first.inner_text())
    ld = [json.loads(t) for t in page.locator('script[type="application/ld+json"]').all_inner_texts()]
    types = {g.get("@type") for d in ld for g in d.get("@graph", [d])}
    check("JSON-LD has WebApplication + FAQPage + BreadcrumbList", {"WebApplication", "FAQPage", "BreadcrumbList"} <= types)
    check("canonical", page.locator("link[rel=canonical]").get_attribute("href") == "https://msaccessexpert.com/tools/vba-64-bit-converter/")
    desc = page.locator("meta[name=description]").get_attribute("content")
    check("meta description 120-165 chars", 120 <= len(desc) <= 165, str(len(desc)))
    check("title <= 60 chars", len(page.title()) <= 60, f"{len(page.title())}: {page.title()}")
    words = len(page.locator("main").inner_text().split())
    check("600+ words of content", words >= 600, str(words))
    page.screenshot(path=os.path.join(SHOTS, "01-landing.png"))

    page.fill("#v64-in", 'Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long')
    page.wait_for_function("document.querySelector('#v64-out').value.length > 0")
    out = page.input_value("#v64-out")
    check("typing converts live", out == 'Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr', out)

    page.click(".v64-sample")
    page.wait_for_selector(".v64-details .hc-finding")
    out = page.input_value("#v64-out")
    check("sample: 6 PtrSafe declares", out.count("Declare PtrSafe") == 6, str(out.count("Declare PtrSafe")))
    check("sample: Type fields converted", "hwndOwner As LongPtr" in out and "lStructSize As Long\n" in out)
    summary = page.locator(".v64-summary").inner_text()
    check("sample: summary", "6 Declare statements" in summary and "to review" in summary and "variable" in summary, summary)
    check("sample: usage note names hApp", "hApp" in page.locator(".v64-details").inner_text())
    check("sample: GetWindowLong snippet", "GetWindowLongPtrA" in page.locator(".v64-details").inner_text())
    page.screenshot(path=os.path.join(SHOTS, "02-converted.png"))
    page.locator("#v64-app").screenshot(path=os.path.join(SHOTS, "03-app-full.png"))

    page.check('input[value="compat"]')
    page.wait_for_function("document.querySelector('#v64-out').value.includes('#If VBA7 Then')")
    out = page.input_value("#v64-out")
    check("compat mode: #If VBA7 blocks with originals", out.count("#If VBA7 Then") >= 2 and "    Private Declare Function FindWindow Lib" in out)

    page.click(".v64-copy")
    page.wait_for_timeout(300)
    clip = page.evaluate("navigator.clipboard.readText()")
    check("copy button", clip.replace("\r\n", "\n") == out, f"{len(clip)} vs {len(out)}")
    with page.expect_download() as d:
        page.click(".v64-download")
    check("download .bas", d.value.suggested_filename == "converted-64-bit.bas")

    page.click(".v64-clear")
    check("clear", page.input_value("#v64-out") == "" and page.locator(".v64-summary").is_hidden())
    page.fill("#v64-in", '<img src=x onerror=alert(1)>\nDeclare Function X Lib "<b>y</b>" (ByVal hWnd As Long) As Long')
    page.wait_for_selector(".v64-details .hc-finding")
    check("no HTML injection from pasted code", page.locator(".v64-details img, .v64-details b").count() == 0)
    check("no requests carrying code to our site", not posts, str(posts[:3]))
    use = [b for b in api_posts if '"event":"use"' in b]
    check("usage count: sent once on copy, with the tool name and event only", len(use) == 1 and len(use[0]) < 200 and "Declare" not in use[0] and "FindWindow" not in use[0], str(api_posts[:3]))

    m = browser.new_context(viewport={"width": 390, "height": 800}, device_scale_factor=2).new_page()
    m.goto(URL, wait_until="networkidle")
    m.click(".v64-sample"); m.wait_for_selector(".v64-details .hc-finding"); m.wait_for_timeout(400)
    overflow = m.evaluate("document.documentElement.scrollWidth - window.innerWidth")
    check("mobile: no horizontal overflow", overflow <= 0, str(overflow))
    m.screenshot(path=os.path.join(SHOTS, "04-mobile.png"))

    hub = ctx.new_page(); hub.goto(BASE + "/tools/", wait_until="networkidle")
    check("hub lists the tools", hub.locator(".hc-hub li").count() >= 2 and hub.locator('a[href$="/tools/vba-64-bit-converter/"]').count() >= 1)
    hub.screenshot(path=os.path.join(SHOTS, "05-hub.png"))
    check("no console errors", not errors, " | ".join(errors[:4]))
    browser.close()

print(f"\n{sum(results)}/{len(results)} passed. Screenshots: {SHOTS}")
sys.exit(0 if all(results) else 1)
