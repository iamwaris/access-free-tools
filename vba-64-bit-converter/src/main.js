// VBA 64-bit Declare Converter: page UI. Mounts on #v64-app (site/tools/vba-64-bit-converter/index.php).
import { convert } from "./convert.js";

const root = document.getElementById("v64-app");
const cfg = JSON.parse(root.dataset.config || "{}");
const input = root.querySelector("#v64-in");
const output = root.querySelector("#v64-out");
const summary = root.querySelector(".v64-summary");
const details = root.querySelector(".v64-details");

function h(tag, attrs, ...kids) {
    const el = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs || {})) {
        if (v === false || v === null || v === undefined) continue;
        if (k === "class") el.className = v;
        else if (k.startsWith("on")) el.addEventListener(k.slice(2), v);
        else el.setAttribute(k, v === true ? "" : v);
    }
    for (const kid of kids.flat()) {
        if (kid === null || kid === undefined || kid === false) continue;
        el.append(kid.nodeType ? kid : document.createTextNode(String(kid)));
    }
    return el;
}
const cap = (t) => t.charAt(0).toUpperCase() + t.slice(1);
const track = (name, params) => { try { if (typeof window.gtag === "function") window.gtag("event", name, params || {}); } catch { /* optional */ } };

const SAMPLE = `Option Compare Database
Option Explicit

Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" _
    (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, _
     ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function GetOpenFileName Lib "comdlg32.dll" Alias "GetOpenFileNameA" (pOpenfilename As OPENFILENAME) As Long

Private Type OPENFILENAME
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    lpstrFilter As String
    lpstrCustomFilter As String
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As String
    nMaxFile As Long
    lpstrFileTitle As String
    nMaxFileTitle As Long
    lpstrInitialDir As String
    lpstrTitle As String
    flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As String
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As String
End Type

Public Sub OpenHelpFile()
    Dim hApp As Long
    hApp = FindWindow("OMain", vbNullString)
    ShellExecute hApp, "open", "C:\\Docs\\Help.pdf", vbNullString, vbNullString, 1
End Sub
`;

const STATUS = {
    converted: ["is-ok", "Converted"],
    review: ["is-warning", "Review"],
    ok: ["is-info", "Already fine"],
    skipped: ["is-info", "Left as is"],
};

let last = null;
// Anonymous usage count: sent when converted code is copied or downloaded. Tool name and "use" only, never the code.
function countUse() {
    if (last && last.stats.declares > 0 && window.msaeTools) window.msaeTools.count("use");
}
function run() {
    const code = input.value;
    const mode = root.querySelector('input[name="v64-mode"]:checked').value;
    if (!code.trim()) {
        output.value = "";
        summary.hidden = true;
        details.replaceChildren();
        last = null;
        return;
    }
    const r = convert(code, { mode });
    last = r;
    output.value = r.output;
    summary.hidden = false;
    const s = r.stats;
    const bits = [];
    if (!s.declares && !r.items.length) bits.push("No Declare statements found in this code.");
    else {
        bits.push(`${s.declares} Declare ${s.declares === 1 ? "statement" : "statements"}`);
        if (s.converted) bits.push(`${s.converted} converted`);
        if (s.review) bits.push(`${s.review} to review`);
        if (s.ok) bits.push(`${s.ok} already fine`);
        if (s.types) bits.push(`${s.types} ${s.types === 1 ? "Type" : "Types"} updated`);
        if (s.usage) bits.push(`${s.usage} ${s.usage === 1 ? "variable" : "variables"} to change`);
    }
    summary.className = "v64-summary " + (s.review || s.usage ? "is-warning" : s.converted || s.types ? "is-ok" : "is-info");
    summary.replaceChildren(h("span", { class: "hc-chip" }, s.review || s.usage ? "Check these" : "Done"), h("span", {}, bits.join(" · ")));
    renderDetails(r);
}

function renderDetails(r) {
    details.replaceChildren();
    const shown = r.items.filter((i) => i.status !== "ok" || i.changes.length);
    if (r.usage.length) {
        details.append(h("article", { class: "hc-finding is-warning" },
            h("div", { class: "hc-finding-head" }, h("span", { class: "hc-chip" }, "Change by hand")),
            h("h3", {}, `${r.usage.length} ${r.usage.length === 1 ? "variable holds" : "variables hold"} a handle or pointer in a Long`),
            h("p", {}, "The converter only rewrites Declare statements and Types. These variables receive a pointer-sized value, and a Long is too small for it on 64-bit Office. The result is an Overflow or type mismatch error, or a crash at run time."),
            h("ul", { class: "hc-items" }, r.usage.map((u) => h("li", {}, `Line ${u.line}: ${u.text}`)))));
    }
    if (!shown.length) return;
    const list = h("div", { class: "hc-findings" });
    for (const item of shown) {
        const [cls, label] = STATUS[item.status] || STATUS.review;
        list.append(h("article", { class: `hc-finding ${cls}` },
            h("div", { class: "hc-finding-head v64-item-head" },
                h("span", { class: "hc-chip" }, label),
                h("span", { class: "hc-id" }, `Line ${item.line}${item.kind === "type" ? " · Type" : ""}${item.known ? " · in Microsoft's list" : ""}`)),
            h("h3", { class: "v64-name" }, item.name),
            item.changes.length ? h("p", {}, cap(item.changes.join("; ")) + ".") : null,
            item.notes.map((n) => h("p", { class: "v64-note" }, n)),
            item.snippet ? h("pre", { class: "v64-snippet" }, item.snippet) : null));
    }
    details.append(h("h2", { class: "hc-h" }, "What changed, line by line"), list);
}

let timer = null;
input.addEventListener("input", () => { clearTimeout(timer); timer = setTimeout(run, 180); });
root.querySelectorAll('input[name="v64-mode"]').forEach((el) => el.addEventListener("change", run));

root.querySelector(".v64-sample").addEventListener("click", () => { input.value = SAMPLE; run(); input.scrollTop = 0; });
root.querySelector(".v64-clear").addEventListener("click", () => { input.value = ""; run(); input.focus(); });
root.querySelector(".v64-copy").addEventListener("click", (e) => {
    if (!output.value) return;
    const btn = e.currentTarget;
    const done = () => { const t = btn.textContent; btn.textContent = "Copied"; setTimeout(() => (btn.textContent = t), 1500); };
    if (navigator.clipboard) navigator.clipboard.writeText(output.value).then(done, () => { output.select(); document.execCommand("copy"); done(); });
    else { output.select(); document.execCommand("copy"); done(); }
    if (last) track("vba64_copy", { declares: last.stats.declares, review: last.stats.review });
    countUse();
});
root.querySelector(".v64-download").addEventListener("click", () => {
    if (!output.value) return;
    countUse();
    const url = URL.createObjectURL(new Blob([output.value.replace(/\r?\n/g, "\r\n")], { type: "text/plain;charset=utf-8" }));
    const a = h("a", { href: url, download: "converted-64-bit.bas" });
    document.body.append(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 3000);
});

root.classList.add("is-ready");
if (cfg.autoSample) { input.value = SAMPLE; run(); }
