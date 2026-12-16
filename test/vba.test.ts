import { describe, it, expect } from 'vitest';
import * as nodefs from 'node:fs';
import * as path from 'node:path';
import * as os from 'node:os';
import { VbaInterpreter, MacroHost, FileSystem, MacroError } from '../src/core/vba/interpreter';
import { tokenize } from '../src/core/vba/lexer';
import { parseModule } from '../src/core/vba/parser';

function nodeFs(): FileSystem {
  let cwd = os.tmpdir();
  return {
    readFile: (p) => new Uint8Array(nodefs.readFileSync(p)),
    writeFile: (p, d) => nodefs.writeFileSync(p, d),
    exists: (p) => nodefs.existsSync(p),
    isDir: (p) => nodefs.existsSync(p) && nodefs.statSync(p).isDirectory(),
    readDir: (p) => nodefs.readdirSync(p),
    mkdir: (p) => nodefs.mkdirSync(p),
    rmdir: (p) => nodefs.rmSync(p, { recursive: true }),
    unlink: (p) => nodefs.unlinkSync(p),
    rename: (a, b) => nodefs.renameSync(a, b),
    copyFile: (a, b) => nodefs.copyFileSync(a, b),
    stat: (p) => { const s = nodefs.statSync(p); return { size: s.size, mtime: s.mtime, isDir: s.isDirectory() }; },
    cwd: () => cwd,
    chdir: (p) => { cwd = p; },
    tempDir: () => os.tmpdir(),
    homeDir: () => os.homedir(),
  };
}

function makeHost(answers: { msg?: number[]; input?: (string | null)[] } = {}) {
  const out: string[] = [];
  const msgs: { prompt: string; buttons: number; title: string }[] = [];
  const host: MacroHost = {
    msgBox: (prompt, buttons, title) => { msgs.push({ prompt, buttons, title }); return answers.msg?.shift() ?? 1; },
    inputBox: () => (answers.input?.length ? answers.input.shift()! : ''),
    debugPrint: (t) => out.push(t),
    fs: nodeFs(),
    environ: (n) => (n === 'HOME' ? '/Users/test' : ''),
    checkInterrupt: () => Date.now() - started > 5000,
  };
  const started = Date.now();
  return { host, out, msgs };
}

function run(code: string, macro = 'Main', opts: { locale?: string; answers?: any } = {}) {
  const h = makeHost(opts.answers);
  const interp = new VbaInterpreter(h.host, { locale: opts.locale || 'en-US' });
  interp.addModule('Module1', 'standard', code);
  const result = interp.run(macro);
  return { ...h, interp, result };
}

function out(code: string, opts: { locale?: string } = {}) {
  return run(`Sub Main()\n${code}\nEnd Sub`, 'Main', opts).out;
}

describe('VBA lexer & parser', () => {
  it('tokenizes suffixes, dates, hex and continuations', () => {
    const t = tokenize('x& = &HFF + 1# _\n  + #1/2/2003#: s$ = "a""b"');
    const kinds = t.map((x) => x.t + ':' + x.v);
    expect(kinds).toContain('id:x');
    expect(t.find((x) => x.v === 'x')!.suffix).toBe('&');
    expect(t.find((x) => x.t === 'num' && x.n === 255)).toBeTruthy();
    expect(t.find((x) => x.t === 'date')!.v).toBe('1/2/2003');
    expect(t.find((x) => x.t === 'str')!.v).toBe('a"b');
  });
  it('parses a typical module', () => {
    const m = parseModule(`Attribute VB_Name = "Module1"
Option Explicit
Private Type Pt
  X As Long
  Y As Long
End Type
Public Const PI = 3.14159
Dim counter As Integer
Function Add(ByVal a As Long, Optional b As Long = 2) As Long
  Add = a + b
End Function
Sub Main()
  Dim i As Integer, s As String
  For i = 1 To 10: s = s & i: Next
  If i > 5 Then Debug.Print "big" Else Debug.Print "small"
End Sub`);
    expect(m.procs.map((p) => p.name)).toEqual(['Add', 'Main']);
    expect(m.options.explicit).toBe(true);
    expect(m.types[0].fields.length).toBe(2);
  });
});

describe('VBA interpreter: core language', () => {
  it('runs loops, conditionals and string building', () => {
    expect(out(`Dim i As Integer, s As String
For i = 1 To 5
  If i Mod 2 = 0 Then
    s = s & "e"
  ElseIf i = 5 Then
    s = s & "five"
  Else
    s = s & i
  End If
Next i
Debug.Print s`)).toEqual(['1e3efive']);
  });

  it('handles For with Step, Exit For, Do loops and While/Wend', () => {
    expect(out(`Dim i, n
For i = 10 To 1 Step -3: n = n & i & ",": Next
Debug.Print n
n = 0
Do While n < 100
  n = n + 7
  If n > 50 Then Exit Do
Loop
Debug.Print n
Do
  n = n - 10
Loop Until n < 0
Debug.Print n
While n < 3: n = n + 1: Wend
Debug.Print n
For i = 1 To 100
  If i = 4 Then Exit For
Next
Debug.Print i`)).toEqual(['10,7,4,1,', ' 56 ', '-4 ', ' 3 ', ' 4 ']);
  });

  it('supports Select Case forms', () => {
    const r = run(`Function Grade(x)
  Select Case x
    Case Is >= 90: Grade = "A"
    Case 80 To 89: Grade = "B"
    Case 70, 75, 79: Grade = "C"
    Case Else: Grade = "F"
  End Select
End Function
Sub Main()
  Debug.Print Grade(95); Grade(85); Grade(75); Grade(10)
End Sub`);
    expect(r.out).toEqual(['ABCF']);
  });

  it('passes ByRef and ByVal correctly', () => {
    const r = run(`Sub Inc(ByRef a As Long, ByVal b As Long)
  a = a + 1: b = b + 1
End Sub
Sub IncDefault(a)
  a = a * 2
End Sub
Sub Main()
  Dim x As Long, y As Long, arr(3) As Long
  x = 1: y = 1
  Inc x, y
  Debug.Print x; y
  IncDefault x
  Debug.Print x
  IncDefault (x)
  Debug.Print x
  arr(2) = 5
  IncDefault arr(2)
  Debug.Print arr(2)
  Call Inc(x, y)
  Debug.Print x
End Sub`);
    expect(r.out).toEqual([' 2  1 ', ' 4 ', ' 4 ', ' 10 ', ' 5 ']);
  });

  it('handles optional, named and ParamArray arguments', () => {
    const r = run(`Function F(a, Optional b As Integer = 10, Optional c)
  F = a + b
  If IsMissing(c) Then F = F & "-nc" Else F = F & "-" & c
End Function
Function Total(ParamArray xs())
  Dim v, t
  For Each v In xs: t = t + v: Next
  Total = t
End Function
Sub Main()
  Debug.Print F(1)
  Debug.Print F(1, 2)
  Debug.Print F(1, c:="z")
  Debug.Print F(b:=5, a:=1)
  Debug.Print Total(1, 2, 3, 4)
End Sub`);
    expect(r.out).toEqual(['11-nc', '3-nc', '11-z', '6-nc', ' 10 ']);
  });

  it('supports arrays, ReDim Preserve, LBound/UBound, Split/Join, Erase', () => {
    expect(out(`Dim a() As String, b, i, m(1 To 2, 1 To 3)
ReDim a(2)
a(0) = "x": a(1) = "y": a(2) = "z"
ReDim Preserve a(3)
a(3) = "w"
Debug.Print Join(a, "-"); UBound(a)
b = Split("a,b,,c", ",")
Debug.Print UBound(b); b(3)
m(2, 3) = 7
Debug.Print LBound(m, 2); UBound(m, 1); m(2, 3)
b = Array(1, 2, 3)
Debug.Print b(0) + b(2)
Erase a
Debug.Print IsArray(a)
Dim e: e = Split("")
Debug.Print UBound(e)`)).toEqual(['x-y-z-w 3 ', ' 3 c', ' 1  2  7 ', ' 4 ', 'True', '-1 ']);
  });

  it('handles On Error Resume Next, On Error GoTo and Resume', () => {
    const r = run(`Function SafeDiv(a, b)
  On Error GoTo Hata
  SafeDiv = a / b
  Exit Function
Hata:
  SafeDiv = "err" & Err.Number
End Function
Sub Main()
  On Error Resume Next
  Dim x
  x = 1 / 0
  Debug.Print Err.Number; Err.Description
  Err.Clear
  Debug.Print Err.Number
  On Error GoTo 0
  Debug.Print SafeDiv(6, 3); SafeDiv(1, 0)
  Debug.Print Retry()
  InLoop
End Sub
Function Retry()
  Dim n, d
  On Error GoTo H
  Retry = 30 / d
  Exit Function
H:
  n = n + 1
  d = n * 10
  Resume
End Function
Sub InLoop()
  Dim i
  On Error GoTo H
  For i = 1 To 3
    If i = 2 Then Err.Raise 5
    Debug.Print i
  Next
  Exit Sub
H:
  Debug.Print "err at"; i
  Resume Next
End Sub`);
    expect(r.out).toEqual([' 11 Division by zero', ' 0 ', ' 2 err11', ' 3 ', ' 1 ', 'err at 2 ', ' 2 ', ' 3 ']);
  });

  it('Resume Next continues after the failing statement and Err.Raise propagates', () => {
    const r = run(`Sub Main()
  On Error GoTo H
  Debug.Print "a"
  Err.Raise vbObjectError + 513, "Src", "Özel hata"
  Debug.Print "b"
  Exit Sub
H:
  Debug.Print Err.Number - vbObjectError; Err.Description; Err.Source
  Resume Next
End Sub`);
    expect(r.out).toEqual(['a', ' 513 Özel hataSrc', 'b']);
  });

  it('reports unhandled runtime errors with number and line', () => {
    const h = makeHost();
    const interp = new VbaInterpreter(h.host, { locale: 'en-US' });
    interp.addModule('Module1', 'standard', `Sub Main()\n  Dim a(2)\n  a(5) = 1\nEnd Sub`);
    try { interp.run('Main'); expect.unreachable(); }
    catch (e: any) {
      expect(e).toBeInstanceOf(MacroError);
      expect(e.info.number).toBe(9);
      expect(e.info.line).toBe(3);
    }
  });

  it('supports user-defined types, enums and constants', () => {
    expect(run(`Type Person
  Name As String
  Age As Integer
End Type
Enum Renk
  Kirmizi = 1
  Yesil
  Mavi = 10
End Enum
Const MAX As Integer = 3
Sub Main()
  Dim p As Person, q As Person
  p.Name = "Ali": p.Age = 30
  q = p
  q.Name = "Veli"
  Debug.Print p.Name; q.Name; p.Age + MAX
  Debug.Print Yesil; Mavi
End Sub`).out).toEqual(['AliVeli 33 ', ' 2  10 ']);
  });

  it('supports With blocks, GoSub/Return, GoTo, static locals', () => {
    expect(run(`Function Counter()
  Static n As Long
  n = n + 1
  Counter = n
End Function
Sub Main()
  Dim c As New Collection
  With c
    .Add "a"
    .Add "b", "kb"
    Debug.Print .Count; .Item("KB")
  End With
  GoSub Sub1
  GoTo Skip
  Debug.Print "never"
Skip:
  Counter
  Counter
  Debug.Print Counter()
  Exit Sub
Sub1:
  Debug.Print "in gosub"
  Return
End Sub`).out).toEqual([' 2 b', 'in gosub', ' 3 ']);
  });

  it('runs class modules with properties, Me, initialize/terminate', () => {
    const h = makeHost();
    const interp = new VbaInterpreter(h.host, { locale: 'en-US' });
    interp.addModule('CHesap', 'class', `Private mBakiye As Double
Public Sahip As String
Private Sub Class_Initialize()
  mBakiye = 100
End Sub
Public Property Get Bakiye() As Double
  Bakiye = mBakiye
End Property
Public Property Let Bakiye(v As Double)
  If v < 0 Then Err.Raise 5
  mBakiye = v
End Property
Public Function Yatir(x As Double) As CHesap
  mBakiye = mBakiye + x
  Set Yatir = Me
End Function`);
    interp.addModule('Module1', 'standard', `Sub Main()
  Dim h As CHesap
  Set h = New CHesap
  h.Sahip = "Ayşe"
  h.Yatir(50).Yatir 25
  Debug.Print h.Sahip; h.Bakiye
  h.Bakiye = 10
  Debug.Print h.Bakiye
  Dim h2 As CHesap
  Set h2 = h
  h2.Bakiye = 1
  Debug.Print h.Bakiye; TypeName(h); h Is h2
  Debug.Print h2 Is Nothing
End Sub`);
    interp.run('Main');
    expect(h.out).toEqual(['Ayşe 175 ', ' 10 ', ' 1 CHesapTrue', 'False']);
  });

  it('supports Dictionary, Collection and For Each', () => {
    expect(out(`Dim d, k, c As New Collection, v
Set d = CreateObject("Scripting.Dictionary")
d.Add "elma", 3
d("armut") = 5
d.Item("elma") = d.Item("elma") + 1
For Each k In d.Keys
  Debug.Print k; d(k)
Next
Debug.Print d.Exists("ARMUT"); d.Count
c.Add 10: c.Add 20: c.Add 30, , 1
For Each v In c: Debug.Print v;: Next
Debug.Print
c.Remove 2
Debug.Print c.Count; c(2)`)).toEqual(['elma 4 ', 'armut 5 ', 'False 2 ', ' 30  10  20 ', ' 2  20 ']);
  });

  it('supports RegExp', () => {
    expect(out(`Dim re, m
Set re = CreateObject("VBScript.RegExp")
re.Pattern = "(\\d+)-(\\d+)"
re.Global = True
For Each m In re.Execute("10-20 and 30-40")
  Debug.Print m.Value; m.FirstIndex; m.SubMatches(1)
Next
Debug.Print re.Replace("1-2 3-4", "$2-$1")
Debug.Print re.Test("abc")`)).toEqual(['10-20 0 20', '30-40 10 40', '2-1 4-3', 'False']);
  });

  it('implements string functions like VBA', () => {
    expect(out(`Debug.Print Len("Merhaba"); InStr("abcabc", "c"); InStr(4, "abcabc", "c"); InStrRev("abcabc", "b")
Debug.Print Left("Merhaba", 3); Right("Merhaba", 2); Mid("Merhaba", 2, 3); Mid("Merhaba", 5)
Debug.Print Replace("a.b.c", ".", "-"); Replace("aaaa", "a", "b", 2, 2)
Debug.Print UCase("abc"); LCase("ABC"); Trim("  x  "); "|" & Space(2) & "|"; String(3, "*")
Debug.Print StrReverse("abc"); StrComp("a", "B"); StrComp("a", "A", vbTextCompare)
Debug.Print Asc("A"); Chr(66); AscW("ş"); ChrW(351)
Debug.Print Val("12.5abc"); Val("  1 2 3"); Str(5); CStr(5)
Debug.Print Hex(255); Hex(-1); Oct(8)
Debug.Print "abc" Like "a*"; "a1" Like "a#"; "b" Like "[a-c]"; "x" Like "[!a-c]"
Dim s As String: s = "Hello"
Mid(s, 2, 3) = "ipp"
Debug.Print s
Debug.Print StrConv("merhaba dünya", vbProperCase)`)).toEqual([
      ' 7  3  6  5 ', 'Merbaerhaba', 'a-b-cbba', 'ABCabcx|  |***', 'cba 1  0 ', ' 65 B 351 ş',
      ' 12.5  123  55', 'FFFFFF10', 'TrueTrueTrueTrue', 'Hippo', 'Merhaba Dünya',
    ]);
  });

  it('implements numeric conversion and rounding like VBA', () => {
    expect(out(`Debug.Print CInt(2.5); CInt(3.5); CInt(-2.5); Round(2.345, 2); Round(0.5); Int(-2.5); Fix(-2.5)
Debug.Print CLng("123"); CDbl("1.5"); 7 \\ 2; 7 Mod 3; -7 Mod 3; 2 ^ 10; 10 / 4
Debug.Print 1 + "2"; "1" & 2; "3" * "4"; True + 1
Debug.Print CBool("True"); CBool(0); IsNumeric("12,345"); IsNumeric("abc"); IsDate("2024-01-15")
Debug.Print TypeName(1); TypeName(100000); TypeName(1.5); TypeName("s"); TypeName(Empty); TypeName(Nothing); VarType(Null)
Debug.Print 1E+20; 0.1 + 0.2; 1 / 3`)).toEqual([
      ' 2  4 -2  2.34  0 -3 -2 ', ' 123  1.5  3  1 -1  1024  2.5 ', ' 3 12 12  0 ', 'TrueFalseTrueFalseTrue',
      'IntegerLongDoubleStringEmptyNothing 1 ', ' 1E+20  0.3  0.333333333333333 ',
    ]);
  });

  it('raises Overflow and Type mismatch', () => {
    expect(() => out(`Dim i As Integer: i = 40000`)).toThrow(/Overflow/);
    expect(() => out(`Dim i As Integer: i = "abc"`)).toThrow(/Type mismatch/);
    expect(() => out(`Dim o As Object: o.Foo`)).toThrow(/Object variable/);
  });

  it('formats numbers and dates with Format()', () => {
    expect(out(`Debug.Print Format(1234.5, "#,##0.00"); "|"; Format(0.256, "0.0%"); "|"; Format(5, "000"); "|"; Format(-3.14159, "0.00")
Debug.Print Format(1234.5, "Standard"); "|"; Format(1234.5, "Currency"); "|"; Format(0, "Yes/No"); "|"; Format(3, "#.##")
Debug.Print Format(DateSerial(2024, 3, 5), "dd.mm.yyyy"); "|"; Format(DateSerial(2024, 3, 5), "mmmm d, yyyy"); "|"; Format(TimeSerial(14, 5, 9), "hh:nn:ss")
Debug.Print Format(TimeSerial(14, 5, 0), "h:mm AM/PM"); "|"; Format("abc", ">"); "|"; Format(123456789, "000-00-0000"); "|"; Format(12345.678, "0.00E+00")
Debug.Print FormatNumber(1234567.891); "|"; FormatPercent(0.1234); "|"; Format(1500000, "#,##0,,\\M")`)).toEqual([
      '1,234.50|25.6%|005|-3.14',
      '1,234.50|$1,234.50|No|3.',
      '05.03.2024|March 5, 2024|14:05:09',
      '2:05 PM|ABC|123-45-6789|1.23E+04',
      '1,234,567.89|12.34%|2M',
    ]);
  });

  it('is locale aware (Turkish decimal comma and dates)', () => {
    expect(out(`Debug.Print CDbl("1,5") * 2; 1.5; Format(1234.5, "#,##0.00"); CStr(0.25)
Debug.Print Format(DateSerial(2024, 1, 15), "dddd d mmmm yyyy"); "|"; CDate("15.01.2024") = DateSerial(2024, 1, 15)
Debug.Print UCase("istanbul"); "|"; MonthName(2)`, { locale: 'tr-TR' })).toEqual([
      ' 3  1,5 1.234,500,25',
      'Pazartesi 15 Ocak 2024|True',
      'İSTANBUL|Şubat',
    ]);
  });

  it('computes dates like VBA', () => {
    expect(out(`Dim d As Date
d = DateSerial(2024, 1, 31)
Debug.Print DateAdd("m", 1, d) = DateSerial(2024, 2, 29); DateDiff("d", d, DateSerial(2024, 3, 1)); DateDiff("m", d, DateSerial(2024, 3, 1))
Debug.Print Year(d); Month(d); Day(d); Weekday(d); Weekday(d, vbMonday); DatePart("q", d)
Debug.Print DateSerial(2024, 13, 1) = DateSerial(2025, 1, 1); DateSerial(2024, 3, 0) = DateSerial(2024, 2, 29)
Debug.Print CLng(DateSerial(2000, 1, 1)); #1/2/2003# = DateSerial(2003, 1, 2)
Debug.Print Format(#3/15/2024 1:30:00 PM#, "yyyy-mm-dd hh:nn"); WeekdayName(1); MonthName(12, True)`)).toEqual([
      'True 30  2 ', ' 2024  1  31  4  3  1 ', 'TrueTrue', ' 36526 True', '2024-03-15 13:30SundayDec',
    ]);
  });

  it('supports MsgBox and InputBox through the host', () => {
    const r = run(`Sub Main()
  Dim r, s
  r = MsgBox("Devam?", vbYesNo + vbQuestion, "Soru")
  If r = vbYes Then Debug.Print "evet"
  s = InputBox("Adınız?")
  Debug.Print "Merhaba " & s
  MsgBox "Bitti"
End Sub`, 'Main', { answers: { msg: [6, 1], input: ['Kürşat'] } });
    expect(r.out).toEqual(['evet', 'Merhaba Kürşat']);
    expect(r.msgs[0]).toEqual({ prompt: 'Devam?', buttons: 36, title: 'Soru' });
    expect(r.msgs[1].prompt).toBe('Bitti');
  });

  it('does file I/O with Open/Print/Line Input and FileSystemObject', () => {
    const dir = nodefs.mkdtempSync(path.join(os.tmpdir(), 'vba-'));
    const f = path.join(dir, 'test.txt').replace(/\\/g, '/');
    const r = run(`Sub Main()
  Dim n As Integer, line As String, fso, ts, cnt
  n = FreeFile
  Open "${f}" For Output As #n
  Print #n, "satır 1"
  Print #n, "satır"; 2
  Write #n, "q", 3, True
  Close #n
  Open "${f}" For Input As #1
  Do While Not EOF(1)
    Line Input #1, line
    Debug.Print line
  Loop
  Close #1
  Set fso = CreateObject("Scripting.FileSystemObject")
  Debug.Print fso.FileExists("${f}"); fso.GetBaseName("${f}"); fso.GetExtensionName("${f}")
  Set ts = fso.OpenTextFile("${f}", 8)
  ts.WriteLine "eklendi"
  ts.Close
  Set ts = fso.OpenTextFile("${f}")
  Do Until ts.AtEndOfStream
    cnt = cnt + 1: line = ts.ReadLine
  Loop
  ts.Close
  Debug.Print cnt; line
  Debug.Print Dir("${dir}/*.txt")
  Kill "${f}"
  Debug.Print Dir("${dir}/*.txt") = ""
End Sub`);
    expect(r.out).toEqual(['satır 1', 'satır 2 ', '"q",3,#TRUE#', 'Truetesttxt', ' 4 eklendi', 'test.txt', 'True']);
  });

  it('calls across modules and qualifies by module name', () => {
    const h = makeHost();
    const interp = new VbaInterpreter(h.host, { locale: 'en-US' });
    interp.addModule('Yardimci', 'standard', `Public Toplam As Long
Public Function Kare(x)
  Kare = x * x
End Function
Private Sub Gizli()
End Sub`);
    interp.addModule('Module1', 'standard', `Sub Main()
  Toplam = 5
  Debug.Print Kare(3); Yardimci.Kare(4); Toplam; Yardimci.Toplam
End Sub`);
    interp.run('Main');
    expect(h.out).toEqual([' 9  16  5  5 ']);
    expect(interp.listMacros().map((m) => m.name)).toEqual(['Main']);
  });

  it('respects Option Explicit and reports compile errors', () => {
    expect(() => run(`Option Explicit\nSub Main()\n  x = 1\nEnd Sub`)).toThrow(/Variable not defined/);
    const h = makeHost();
    const interp = new VbaInterpreter(h.host);
    interp.addModule('Bad', 'standard', `Sub Main()\n  If x Then\nEnd Sub`);
    expect(interp.compileErrors().length).toBe(1);
    expect(() => interp.run('Bad.Main')).toThrow();
  });

  it('handles recursion, Exit Function, and function name as variable', () => {
    expect(run(`Function Fact(n As Long) As Double
  If n <= 1 Then Fact = 1: Exit Function
  Fact = n * Fact(n - 1)
End Function
Function Fib(n)
  If n < 2 Then
    Fib = n
  Else
    Fib = Fib(n - 1) + Fib(n - 2)
  End If
End Function
Sub Main()
  Debug.Print Fact(10); Fib(15)
End Sub`).out).toEqual([' 3628800  610 ']);
  });

  it('Rnd follows the VBA generator sequence', () => {
    const r = out(`Debug.Print Rnd(); Rnd(); Rnd()`);
    // VBA without Randomize: 0.7055475, 0.533424, 0.5795186
    const nums = r[0].trim().split(/\s+/).map(Number);
    expect(nums[0]).toBeCloseTo(0.7055475, 6);
    expect(nums[1]).toBeCloseTo(0.533424, 6);
    expect(nums[2]).toBeCloseTo(0.5795186, 6);
  });
});

describe('MS-OFORMS colors', () => {
  it('keeps system colors symbolic and converts RGB colors', async () => {
    const { oleColor } = await import('../src/core/vba/forms');
    const { colorToCss } = await import('../src/core/om/userform');
    expect(oleColor(0x8000000f)).toBe('sys:15');
    expect(oleColor(-2147483633)).toBe('sys:15');
    expect(oleColor(0x0000ff)).toBe('#ff0000');
    expect(oleColor(0x00ff8000)).toBe('#0080ff');
    expect(colorToCss(0x80000012)).toBe('sys:18');
    expect(colorToCss(0x00ff00)).toBe('#00ff00');
  });
});

describe('VBA class events and interfaces', () => {
  it('RaiseEvent reaches WithEvents handlers, ByRef arguments come back', () => {
    const h = makeHost();
    const interp = new VbaInterpreter(h.host, { locale: 'en-US' });
    interp.addModule('CCounter', 'class', `Public Event Changed(ByVal NewValue As Long, Cancel As Boolean)
Private mValue As Long
Public Sub Add(n As Long)
  Dim c As Boolean
  RaiseEvent Changed(mValue + n, c)
  If Not c Then mValue = mValue + n
End Sub
Public Property Get Value() As Long
  Value = mValue
End Property`);
    interp.addModule('CWatcher', 'class', `Private WithEvents mCounter As CCounter
Public Sub Watch(c As CCounter)
  Set mCounter = c
End Sub
Public Sub Release()
  Set mCounter = Nothing
End Sub
Private Sub mCounter_Changed(ByVal NewValue As Long, Cancel As Boolean)
  Debug.Print "changed " & NewValue
  If NewValue > 10 Then Cancel = True
End Sub`);
    interp.addModule('Module1', 'standard', `Sub Main()
  Dim c As New CCounter, w As New CWatcher
  c.Add 1
  w.Watch c
  c.Add 4
  c.Add 20
  Debug.Print "value " & c.Value
  w.Release
  c.Add 2
  Debug.Print "value " & c.Value
End Sub`);
    interp.run('Main');
    expect(h.out).toEqual(['changed 5', 'changed 25', 'value 5', 'value 7']);
  });

  it('Implements: calls through the interface reach Iface_Member, TypeOf sees the interface', () => {
    const h = makeHost();
    const interp = new VbaInterpreter(h.host, { locale: 'en-US' });
    interp.addModule('IShape', 'class', `Public Function Area() As Double
End Function
Public Property Get Name() As String
End Property`);
    interp.addModule('CSquare', 'class', `Implements IShape
Public Side As Double
Private Function IShape_Area() As Double
  IShape_Area = Side * Side
End Function
Private Property Get IShape_Name() As String
  IShape_Name = "kare"
End Property`);
    interp.addModule('Module1', 'standard', `Sub Main()
  Dim sq As New CSquare
  sq.Side = 3
  Dim s As IShape
  Set s = sq
  Debug.Print s.Name & " " & s.Area
  Debug.Print (TypeOf s Is IShape) & " " & (TypeOf sq Is CSquare)
End Sub`);
    interp.run('Main');
    expect(h.out).toEqual(['kare 9', 'True True']);
  });
});
