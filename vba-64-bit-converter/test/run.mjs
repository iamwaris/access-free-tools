// node test/run.mjs  → assertions for the converter
import { convert } from "../src/convert.js";
let pass = 0, fail = 0;
const t = (name, cond, extra = "") => { cond ? pass++ : fail++; console.log((cond ? "PASS " : "FAIL ") + name + (cond || !extra ? "" : "\n     " + extra)); };
const one = (code, opts) => convert(code, opts);

let r = one('Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long');
t("FindWindow: PtrSafe + LongPtr return", r.output === 'Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr', r.output);
t("FindWindow: status converted", r.items[0].status === "converted" && r.items[0].known);

r = one('Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)');
t("Sleep: only PtrSafe", r.output === 'Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)', r.output);

r = one('Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long');
t("SendMessage: hwnd, wParam, return", r.output === 'Public Declare PtrSafe Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, lParam As Any) As LongPtr', r.output);

r = one('Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)');
t("CopyMemory: Length LongPtr", /ByVal Length As LongPtr\)$/.test(r.output), r.output);

r = one('Declare Function GetTickCount& Lib "kernel32" ()');
t("type char return kept", r.output === 'Declare PtrSafe Function GetTickCount& Lib "kernel32" ()', r.output);
r = one('Declare Function GetDesktopWindow& Lib "user32" ()');
t("type char return converted", r.output === 'Declare PtrSafe Function GetDesktopWindow Lib "user32" () As LongPtr', r.output);
r = one('Declare Function ShowWindow Lib "user32" (ByVal hwnd&, ByVal nCmdShow&) As Long');
t("type char params", r.output === 'Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal nCmdShow&) As Long', r.output);

r = one('Private Declare Function RegOpenKeyEx Lib "advapi32.dll" Alias "RegOpenKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long');
t("RegOpenKeyEx: ByRef phkResult → LongPtr, return stays Long", /ByVal hKey As LongPtr/.test(r.output) && /phkResult As LongPtr\) As Long$/.test(r.output), r.output);

r = one('Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As Long, lpdwProcessId As Long) As Long');
t("ByRef Long out-param stays Long", /lpdwProcessId As Long\) As Long$/.test(r.output), r.output);

r = one('Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As Long');
t("PtrSafe present but handle still Long is fixed", /As LongPtr$/.test(r.output) && r.items[0].changes.length === 1, r.output);
r = one('Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr');
t("already correct: untouched, status ok", r.items[0].status === "ok" && r.stats.ok === 1);

r = one('Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long');
t("GetWindowLong: review note + snippet", r.items[0].status === "review" && /GetWindowLongPtrA/.test(r.items[0].snippet) && /ByVal hwnd As LongPtr, ByVal nIndex As Long\) As Long$/.test(r.output), r.output);

r = one('Declare Function WindowFromPoint Lib "user32" (ByVal xPoint As Long, ByVal yPoint As Long) As Long');
t("WindowFromPoint: POINT warning", r.items[0].notes.some((n) => /LongLong/.test(n)) && /As LongPtr$/.test(r.output), JSON.stringify(r.items[0]));

r = one('Private Declare Function MyFunc Lib "mylib.dll" (ByVal hWnd As Long, ByVal count As Long, ByVal lpBuffer As Long) As Long');
t("unknown API: heuristic + review", r.items[0].status === "review" && r.output === 'Private Declare PtrSafe Function MyFunc Lib "mylib.dll" (ByVal hWnd As LongPtr, ByVal count As Long, ByVal lpBuffer As LongPtr) As Long', r.output);

r = one('Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" _\n    (ByVal hwnd As Long, ByVal lpOperation As String, _\n     ByVal lpFile As String, ByVal lpParameters As String, _\n     ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long  \' open a file');
t("continuation lines joined, comment kept", /^Declare PtrSafe Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" \(ByVal hwnd As LongPtr,/.test(r.output) && /As LongPtr ' open a file$/.test(r.output) && r.output.split("\n").every((l) => l.length <= 125), r.output);

const mod = `Option Explicit
Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hwnd As Long) As Long

Private Type OPENFILENAME
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    lpstrFilter As String
    lCustData As Long
    lpfnHook As Long
End Type

Sub Test()
    Dim h As Long, n As Long
    h = FindWindow(vbNullString, "Untitled - Notepad") ' find it
    n = SetForegroundWindow(h)
End Sub`;
r = one(mod);
t("module: Type fields converted", /hwndOwner As LongPtr/.test(r.output) && /hInstance As LongPtr/.test(r.output) && /lStructSize As Long\n/.test(r.output) && /lpfnHook As LongPtr/.test(r.output), r.output);
t("module: usage note for h, not for n", r.usage.length === 1 && r.usage[0].variable === "h" && r.usage[0].line === 16, JSON.stringify(r.usage));
t("module: rest of code untouched", r.output.includes('    h = FindWindow(vbNullString, "Untitled - Notepad") \' find it'));

r = one(mod, { mode: "compat" });
t("compat: one #If VBA7 block for adjacent declares, one for the type", (r.output.match(/#If VBA7 Then/g) || []).length === 2 && (r.output.match(/#Else/g) || []).length === 2, r.output);
t("compat: original kept in #Else", /#Else\n    Private Declare Function FindWindow Lib/.test(r.output));

const already = `#If VBA7 Then
    Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As Long
#Else
    Private Declare Function GetActiveWindow Lib "user32" () As Long
#End If`;
r = one(already, { mode: "compat" });
t("existing #If VBA7: fixes the VBA7 branch only, no re-wrap", r.output.split("\n")[1] === '    Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr' && r.output.split("\n")[3] === '    Private Declare Function GetActiveWindow Lib "user32" () As Long' && (r.output.match(/#If/g) || []).length === 1 && r.stats.skipped === 1, r.output);

r = one('Private Declare Function rtcCallByName Lib "msvbvm60.dll" (ByVal o As Object) As Long');
t("no 64-bit library warning", r.items[0].notes.some((n) => /no 64-bit version/.test(n)));
r = one("Sub A()\r\n    MsgBox \"Declare nothing\"\r\nEnd Sub");
t("no declares: output identical, CRLF kept", r.output === "Sub A()\r\n    MsgBox \"Declare nothing\"\r\nEnd Sub" && r.stats.declares === 0);
r = one('Declare Function FindWindowW Lib "user32" (ByVal a As Long, ByVal b As Long) As Long');
t("W variant resolved via A entry", r.items[0].known && /As LongPtr$/.test(r.output), r.output);

console.log(`\n${pass}/${pass + fail} passed`);
process.exit(fail ? 1 : 0);
