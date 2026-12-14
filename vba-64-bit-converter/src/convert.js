// VBA 32-bit -> 64-bit Declare converter. Pure logic, no DOM: used by the page bundle and by the Node tests.
import { API } from "./api-table.js";

const TYPECHAR = { "&": "Long", "%": "Integer", "$": "String", "!": "Single", "#": "Double", "@": "Currency", "^": "LongLong" };

// Parameter names that almost always carry a handle or pointer. Used only when the API is not in Microsoft's list.
const PTR_PARAM = /^(hwnd\w*|hdc\w*|hinst\w*|hmod\w*|hkey\w*|hbm\w*|hicon\w*|hmenu\w*|hcursor\w*|hbrush\w*|hpen\w*|hfont\w*|hrgn\w*|hglobal\w*|hmem\w*|hfile\w*|hprocess\w*|hthread\w*|hobject\w*|hhook\w*|hevent\w*|hmutex\w*|himl\w*|h[A-Z]\w*|handle\w*|\w*handle|lp[A-Z]\w*|lpfn\w*|pv[A-Z]\w*|p[A-Z][a-z]\w*|\w*ptr|\w*pointer|\w*addr|\w*address|wparam|lparam|dwextrainfo|dwcallback|dwuser|dwrefdata|dwinstance)$/;
const PTR_PARAM_CI = /^(wparam|lparam|dwextrainfo|dwcallback|dwuser|dwrefdata|dwinstance|hwnd\w*|hdc\w*|\w*handle|\w*ptr|\w*pointer)$/i;
const PTR_RETURN = /^(Create(?!Directory|Process$)\w*|Open(?!Clipboard|Icon)\w+|Load(Library|Image|Icon|Cursor|Bitmap|Menu|Accelerators|Resource)\w*|Find(Window|Resource|FirstFile|FirstChangeNotification)\w*|Get(DC|WindowDC|Module\w*Handle\w*|CurrentProcess|CurrentThread|ProcessHeap|StdHandle|Parent|Window|Desktop\w*|ForegroundWindow|ActiveWindow|Focus|Capture|Menu|SubMenu|SystemMenu|StockObject|Clipboard\w*|Prop\w*|DlgItem|Ancestor|TopWindow|NextWindow|LastActivePopup|ShellWindow|ProcAddress|KeyboardLayout|CurrentObject|Cursor)|Set(Parent|Focus|Capture|ActiveWindow|WindowsHook\w*|Timer|Cursor|ClipboardViewer)|Select(Object|Palette)|\w*Alloc\w*|\w*Lock$|Copy(Icon|Image|Cursor)|Begin(Paint|DeferWindowPos)|WindowFrom\w+|ChildWindowFrom\w+|ImageList_Create|SH(BrowseForFolder|GetFileInfo)\w*|lstrcpy\w*|lstrcat\w*|CallWindowProc\w*|DefWindowProc\w*|SendMessage\w*|DispatchMessage\w*|CallNextHookEx)$/i;
const NO_64BIT_LIB = /^(msvbvm\d+|vb6\w*|vbe6|vba6|vba332)(\.dll)?$/i;
const POINT_BY_VALUE = new Set(["windowfrompoint", "childwindowfrompoint", "childwindowfrompointex", "dragdetect", "menuitemfrompoint"]);
const LONG_PTR_VARIANT = { getwindowlong: "GetWindowLongPtr", setwindowlong: "SetWindowLongPtr", getclasslong: "GetClassLongPtr", setclasslong: "SetClassLongPtr" };

const DECLARE = /^(\s*)((?:Public|Private)\s+)?Declare\s+(PtrSafe\s+)?(Function|Sub)\s+([A-Za-z_]\w*)([%&!#@$^]?)\s+Lib\s+"([^"]*)"(?:\s+Alias\s+"([^"]*)")?\s*(?:\((.*)\))?\s*(?:As\s+([\w.]+)(\(\))?)?\s*$/i;
const PARAM = /^(Optional\s+)?(ByVal\s+|ByRef\s+)?(ParamArray\s+)?([A-Za-z_]\w*)([%&!#@$^]?)(\(\))?(?:\s+As\s+([\w.]+))?(\s*=.*)?$/i;

/** Splits a code line into code and trailing comment, respecting string literals. */
function splitComment(line) {
    let inString = false;
    for (let i = 0; i < line.length; i++) {
        const ch = line[i];
        if (ch === '"') inString = !inString;
        else if (ch === "'" && !inString) return [line.slice(0, i).replace(/\s+$/, ""), line.slice(i)];
    }
    return [line.replace(/\s+$/, ""), ""];
}

function splitParams(s) {
    const out = [];
    let depth = 0, cur = "", inString = false;
    for (const ch of s) {
        if (ch === '"') inString = !inString;
        if (!inString) {
            if (ch === "(") depth++;
            else if (ch === ")") depth--;
            else if (ch === "," && depth === 0) { out.push(cur.trim()); cur = ""; continue; }
        }
        cur += ch;
    }
    if (cur.trim()) out.push(cur.trim());
    return out;
}

/** Physical lines -> logical statements (line continuations joined), keeping the physical range of each. */
function logicalLines(lines) {
    const out = [];
    for (let i = 0; i < lines.length; i++) {
        const start = i;
        let text = lines[i];
        while (/(^|\s)_\s*$/.test(splitComment(text)[0]) && i + 1 < lines.length) {
            text = splitComment(text)[0].replace(/\s*_\s*$/, " ") + lines[++i].replace(/^\s+/, "");
        }
        out.push({ start, end: i, text, continued: i > start });
    }
    return out;
}

function lookup(entry, paramCount) {
    const key = entry.toLowerCase();
    const candidates = [key];
    if (!/[aw]$/.test(key)) candidates.push(key + "a");
    if (/w$/.test(key)) candidates.push(key.slice(0, -1) + "a", key.slice(0, -1));
    if (/a$/.test(key)) candidates.push(key.slice(0, -1));
    for (const k of candidates) {
        const v = API.d[k];
        if (!v) continue;
        const shapes = v.split("|");
        const exact = shapes.find((s) => s.length === paramCount + 1);
        return { flags: exact || null, shapes, key: k };
    }
    return null;
}

function wrap(line, indent) {
    if (line.length <= 110) return [line];
    const open = line.indexOf("(");
    if (open < 0) return [line];
    const head = line.slice(0, open + 1);
    const close = line.lastIndexOf(")");
    const parts = splitParams(line.slice(open + 1, close));
    const pad = indent + "        ";
    const out = [];
    let cur = head;
    parts.forEach((p, i) => {
        const piece = p + (i < parts.length - 1 ? ", " : "");
        if (cur.length + piece.length > 104 && cur.trim() !== "") { out.push(cur.replace(/\s+$/, "") + " _"); cur = pad; }
        cur += piece;
    });
    out.push(cur + line.slice(close));
    return out;
}

function convertDeclare(m, opts) {
    const [, indent, scope, ptrSafe, kind, name, retChar, lib, alias, paramText, retAs, retArr] = m;
    const item = { kind: "declare", name, lib, changes: [], notes: [], status: "ok", returnsPtr: false };
    const params = splitParams(paramText || "");
    const entry = alias && !/^#/.test(alias) ? alias : name;
    const known = lookup(entry, params.length);
    const flags = known && known.flags;
    item.known = !!flags;

    if (!ptrSafe) item.changes.push("added PtrSafe");
    if (NO_64BIT_LIB.test(lib.replace(/^.*[\\/]/, ""))) {
        item.notes.push(`${lib} has no 64-bit version. This call cannot work in 64-bit Office and needs a replacement, not a conversion.`);
    }

    // Return type
    let retType = retAs || (retChar ? TYPECHAR[retChar] : kind.toLowerCase() === "function" ? "Variant" : "");
    const retIsLong = /^long$/i.test(retType);
    let newRet = retType;
    if (kind.toLowerCase() === "function") {
        if (flags) {
            if (flags[0] === "P" && retIsLong) { newRet = "LongPtr"; item.changes.push("return value Long → LongPtr"); }
            else if (flags[0] === "-" && /^longptr$/i.test(retType)) item.notes.push("Returns LongPtr here, but Microsoft declares the return value as Long. Check it.");
        } else if (!known && retIsLong && PTR_RETURN.test(name)) {
            newRet = "LongPtr";
            item.changes.push("return value Long → LongPtr (guessed from the function name)");
        }
        item.returnsPtr = /^longptr$/i.test(newRet);
    }

    // Parameters
    const newParams = params.map((p, i) => {
        const pm = PARAM.exec(p);
        if (!pm) return p;
        const [, optional, passing, paramArray, pname, pchar, parr, pAs, pdefault] = pm;
        const type = pAs || (pchar ? TYPECHAR[pchar] : "Variant");
        const byVal = /^byval/i.test(passing || "");
        let newType = null;
        if (/^long$/i.test(type)) {
            if (flags) {
                const f = flags[i + 1];
                if ((f === "P" && byVal) || (f === "R" && !byVal)) newType = "LongPtr";
                else if (f === "R" && byVal) newType = "LongPtr";
            } else if (!known && byVal && (PTR_PARAM.test(pname) || PTR_PARAM_CI.test(pname))) {
                newType = "LongPtr";
            }
        } else if (/^longptr$/i.test(type) && flags && flags[i + 1] === "-" ) {
            item.notes.push(`${pname} is LongPtr here, but Microsoft declares it as a 32-bit value. Check it.`);
        }
        if (!newType) return p;
        item.changes.push(`${pname} Long → LongPtr${flags ? "" : " (guessed from the name)"}`);
        return `${optional || ""}${passing || ""}${paramArray || ""}${pname}${parr || ""} As ${newType}${pdefault || ""}`;
    });

    // Special cases
    const base = entry.toLowerCase().replace(/[aw]$/, "");
    if (LONG_PTR_VARIANT[base] && !/ptr[aw]?$/i.test(entry)) {
        item.notes.push(`${name} only handles 32-bit values. If you use it to read or set a pointer or handle (GWL_WNDPROC, GWL_HINSTANCE, GWL_HWNDPARENT, GWL_USERDATA, GCL_HICON and so on), switch to ${LONG_PTR_VARIANT[base]} inside an #If Win64 block.`);
        item.snippet = longPtrSnippet(base, /w$/i.test(entry) ? "W" : "A");
    }
    if (POINT_BY_VALUE.has(entry.toLowerCase()) && params.length === (known ? Math.max(...known.shapes.map((s) => s.length)) - 1 : -1)) {
        item.notes.push(`${name} takes a POINT by value. In 64-bit Office the x and y Longs must be passed as one LongLong, so this declaration needs a separate #If Win64 version.`);
    }
    if (known && !flags) {
        item.notes.push(`Microsoft's declaration of ${entry} has ${known.shapes.map((s) => s.length - 1).join(" or ")} parameters and this one has ${params.length}, so the parameters could not be matched. Check each handle and pointer by hand.`);
    }
    if (!known) {
        item.notes.push(`${entry} is not in Microsoft's Win32API_PtrSafe list. PtrSafe was added${item.changes.length > 1 ? " and likely handles and pointers were changed by name" : ""}, but check every parameter against the API documentation.`);
    }

    let namePart = name;
    let retPart = "";
    if (kind.toLowerCase() === "function") {
        if (retAs) retPart = ` As ${newRet}${retArr || ""}`;
        else if (retChar) {
            if (newRet === retType) namePart = name + retChar;
            else retPart = ` As ${newRet}`;
        }
    }
    const line = `${indent}${scope || ""}Declare PtrSafe ${kind} ${namePart} Lib "${lib}"${alias ? ` Alias "${alias}"` : ""} (${newParams.join(", ")})${retPart}`;
    item.status = item.notes.length ? "review" : item.changes.length ? "converted" : "ok";
    return { item, line, indent };
}

function longPtrSnippet(base, suffix) {
    const names = { getwindowlong: ["GetWindowLong", "(ByVal hWnd As LongPtr, ByVal nIndex As Long)"], setwindowlong: ["SetWindowLong", "(ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr)"], getclasslong: ["GetClassLong", "(ByVal hWnd As LongPtr, ByVal nIndex As Long)"], setclasslong: ["SetClassLong", "(ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr)"] };
    const [fn, args] = names[base];
    return [
        "#If Win64 Then",
        `    Private Declare PtrSafe Function ${fn}Ptr Lib "user32" Alias "${fn}Ptr${suffix}" ${args} As LongPtr`,
        "#Else",
        `    Private Declare PtrSafe Function ${fn}Ptr Lib "user32" Alias "${fn}${suffix}" ${args} As LongPtr`,
        "#End If",
    ].join("\n");
}

/**
 * @param code VBA source (a whole module or just the Declare lines)
 * @param opts { mode: "vba7" | "compat" }  compat wraps each change in #If VBA7 ... #Else (original) ... #End If
 */
export function convert(code, opts = {}) {
    const mode = opts.mode === "compat" ? "compat" : "vba7";
    const eol = /\r\n/.test(code) ? "\r\n" : "\n";
    const lines = code.split(/\r?\n/);
    const logical = logicalLines(lines);
    const items = [];
    const edits = []; // { start, end, lines[] , original[] }
    const stack = []; // conditional compilation frames
    const inLegacyBranch = () => stack.some((f) => f.ptrAware && f.branch === "else");
    const inVba7Branch = () => stack.some((f) => f.vba7 && f.branch === "if");

    for (let li = 0; li < logical.length; li++) {
        const L = logical[li];
        const [codePart, comment] = splitComment(L.text);
        const trimmed = codePart.trim();

        // Conditional compilation
        let c;
        if ((c = /^#If\s+(.*?)\s+Then$/i.exec(trimmed))) {
            const cond = c[1];
            const negated = /\bNot\b|=\s*0|=\s*False/i.test(cond);
            stack.push({ vba7: /\bVBA7\b/i.test(cond) && !negated, ptrAware: /\bVBA7\b/i.test(cond) && !negated, branch: "if" });
            continue;
        }
        if (/^#ElseIf\b/i.test(trimmed)) { if (stack.length) stack[stack.length - 1].branch = "elseif"; continue; }
        if (/^#Else\b/i.test(trimmed)) { if (stack.length) stack[stack.length - 1].branch = "else"; continue; }
        if (/^#End\s+If\b/i.test(trimmed)) { stack.pop(); continue; }

        // Declare statements
        const m = DECLARE.exec(codePart);
        if (m) {
            if (inLegacyBranch()) {
                items.push({ kind: "declare", name: m[5], line: L.start + 1, status: "skipped", changes: [], notes: ["Left as it is: this is the #Else branch for Office 2007 and older."] });
                continue;
            }
            const { item, line, indent } = convertDeclare(m, opts);
            item.line = L.start + 1;
            items.push(item);
            if (item.changes.length) {
                const out = L.continued ? wrap(line, indent) : [line];
                if (comment) out[out.length - 1] += " " + comment;
                edits.push({ start: L.start, end: L.end, lines: out, original: lines.slice(L.start, L.end + 1), wrapOk: !inVba7Branch(), indent });
            }
            continue;
        }
        if (/^\s*((Public|Private)\s+)?Declare\b/i.test(codePart)) {
            items.push({ kind: "declare", name: (/(?:Function|Sub)\s+(\w+)/i.exec(codePart) || [])[1] || "?", line: L.start + 1, status: "review", changes: [], notes: ["This Declare statement could not be parsed. Convert it by hand."] });
            continue;
        }

        // Type blocks
        const tm = /^(\s*)((?:Public|Private)\s+)?Type\s+([A-Za-z_]\w*)\s*$/i.exec(codePart);
        if (tm) {
            const typeName = tm[3];
            const knownFields = API.t[typeName.toLowerCase()];
            const item = { kind: "type", name: typeName, line: L.start + 1, changes: [], notes: [], status: "ok", known: !!knownFields };
            const start = L.start;
            const body = [];
            let end = li;
            for (let k = li + 1; k < logical.length; k++) {
                end = k;
                if (/^\s*End\s+Type\b/i.test(logical[k].text)) break;
                body.push(logical[k]);
            }
            const suspects = [];
            const newBody = body.map((B) => {
                const [bc, bcomment] = splitComment(B.text);
                const fm = /^(\s*)([A-Za-z_]\w*)(\([^)]*\))?\s+As\s+Long\s*$/i.exec(bc);
                if (!fm) return lines.slice(B.start, B.end + 1);
                if (knownFields && knownFields.includes(fm[2].toLowerCase())) {
                    item.changes.push(`${fm[2]} Long → LongPtr`);
                    return [`${fm[1]}${fm[2]}${fm[3] || ""} As LongPtr${bcomment ? " " + bcomment : ""}`];
                }
                if (!knownFields && (PTR_PARAM.test(fm[2]) || PTR_PARAM_CI.test(fm[2]))) suspects.push(fm[2]);
                return lines.slice(B.start, B.end + 1);
            });
            if (suspects.length) item.notes.push(`${typeName} is not in Microsoft's list, so nothing was changed. These fields look like handles or pointers and probably need LongPtr: ${suspects.join(", ")}. A wrong size here shifts every field after it.`);
            item.status = item.notes.length ? "review" : item.changes.length ? "converted" : "ok";
            if (!inLegacyBranch() && (item.changes.length || item.notes.length)) items.push(item);
            if (!inLegacyBranch() && item.changes.length) {
                const endLine = logical[end].end;
                edits.push({ start, end: endLine, lines: [lines[start], ...newBody.flat(), ...lines.slice(logical[end].start, endLine + 1)], original: lines.slice(start, endLine + 1), wrapOk: !inVba7Branch(), indent: tm[1] });
            }
            li = end;
            continue;
        }
    }

    // Apply edits, grouping neighbours into one #If VBA7 block in compat mode.
    const out = [];
    let pos = 0;
    for (let e = 0; e < edits.length; e++) {
        const edit = edits[e];
        out.push(...lines.slice(pos, edit.start));
        if (mode === "compat" && edit.wrapOk) {
            const group = [edit];
            while (e + 1 < edits.length && edits[e + 1].wrapOk && edits[e + 1].start === group[group.length - 1].end + 1) group.push(edits[++e]);
            const ind = group[0].indent || "";
            out.push(`${ind}#If VBA7 Then`);
            for (const g of group) out.push(...g.lines.map((l) => "    " + l));
            out.push(`${ind}#Else`);
            for (const g of group) out.push(...g.original.map((l) => "    " + l));
            out.push(`${ind}#End If`);
            pos = group[group.length - 1].end + 1;
        } else {
            out.push(...edit.lines);
            pos = edit.end + 1;
        }
    }
    out.push(...lines.slice(pos));

    // Usage review: Long variables that receive a LongPtr.
    const usage = [];
    const ptrFuncs = items.filter((i) => i.kind === "declare" && i.returnsPtr).map((i) => i.name);
    const longVars = new Set();
    for (const l of lines) {
        const code = splitComment(l)[0];
        if (/\bDeclare\b/i.test(code)) continue;
        for (const v of code.matchAll(/\b([A-Za-z_]\w*)(?:\([^)]*\))?\s+As\s+Long\b/gi)) longVars.add(v[1].toLowerCase());
        for (const v of code.matchAll(/\b(?:Dim|Private|Public|Static|,)\s*([A-Za-z_]\w*)&/gi)) longVars.add(v[1].toLowerCase());
    }
    const callRe = new RegExp(`^\\s*(?:Set\\s+|Let\\s+)?([A-Za-z_][\\w.]*)\\s*=\\s*(${[...ptrFuncs, "VarPtr", "StrPtr", "ObjPtr"].map((n) => n.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).join("|")})\\b`, "i");
    lines.forEach((l, i) => {
        const code = splitComment(l)[0];
        const c = callRe.exec(code);
        if (c && longVars.has(c[1].toLowerCase())) {
            usage.push({ line: i + 1, variable: c[1], source: c[2], text: `${c[1]} is declared As Long but receives a pointer-sized value from ${c[2]}. Declare it As LongPtr.` });
        }
    });

    const declares = items.filter((i) => i.kind === "declare");
    return {
        output: out.join(eol),
        items,
        usage,
        stats: {
            declares: declares.length,
            converted: declares.filter((i) => i.status === "converted").length,
            review: items.filter((i) => i.status === "review").length,
            changed: declares.filter((i) => i.changes.length).length,
            ok: items.filter((i) => i.status === "ok").length,
            skipped: items.filter((i) => i.status === "skipped").length,
            types: items.filter((i) => i.kind === "type" && i.changes.length).length,
            usage: usage.length,
        },
    };
}
