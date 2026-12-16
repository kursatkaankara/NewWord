import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { WordApp, WordAppHost } from '../src/core/om/app';
import { WordDocument, docFromText } from '../src/core/model/document';
import { readDocx } from '../src/core/formats/docx/reader';
import { MacroError } from '../src/core/vba/interpreter';

const FX = __dirname + '/fixtures/';

function setup(text: string, code: string, extra: Partial<WordAppHost> = {}) {
  const out: string[] = [];
  const msgs: string[] = [];
  const host: WordAppHost = {
    msgBox: (p) => { msgs.push(p); return 1; },
    inputBox: () => '',
    debugPrint: (t) => out.push(...t.replace(/\r?\n$/, '').split(/\r?\n/)),
    ...extra,
  };
  const app = new WordApp(host, { lang: 'en' });
  const wd = new WordDocument(docFromText(text));
  wd.vba = { name: 'Project', modules: [{ name: 'ThisDocument', type: 'document', code: '' }, { name: 'Module1', type: 'standard', code }], raw: null, dirty: true };
  const ctx = app.addDocument(wd, { fireEvents: false });
  const run = (name = 'Test') => {
    try { app.runMacro(name); } catch (e: any) {
      if (e instanceof MacroError) throw new Error(e.message + ` (${e.info.module}.${e.info.proc} line ${e.info.line})`);
      throw e;
    }
    return out;
  };
  return { app, ctx, out, msgs, run, text: () => ctx.main.map.text(0, ctx.main.map.length) };
}

const T2 = 'Hello world\nSecond line';

describe('Range basics', () => {
  it('reports text, positions and counts like Word', () => {
    const { run } = setup(T2, `
Sub Test()
  Dim r As Range
  Set r = ActiveDocument.Content
  Debug.Print r.Start; r.End
  Debug.Print ActiveDocument.Paragraphs.Count
  Debug.Print ActiveDocument.Paragraphs(1).Range.Text = "Hello world" & vbCr
  Debug.Print ActiveDocument.Words.Count
  Debug.Print ActiveDocument.Characters.Count
  Debug.Print ActiveDocument.Words(2) & "|"
  Debug.Print ActiveDocument.Paragraphs(2).Range.Start
End Sub`);
    expect(run()).toEqual([' 0  24 ', ' 2 ', 'True', ' 6 ', ' 24 ', 'world|', ' 12 ']);
  });

  it('InsertAfter / InsertBefore extend the range', () => {
    const { run, text } = setup(T2, `
Sub Test()
  Dim r As Range
  Set r = ActiveDocument.Range(0, 5)
  r.InsertAfter "!!"
  Debug.Print r.Text
  r.InsertBefore ">"
  Debug.Print r.Text
  Debug.Print r.Start; r.End
End Sub`);
    expect(run()).toEqual(['Hello!!', '>Hello!!', ' 0  8 ']);
    expect(text()).toBe('>Hello!! world\rSecond line\r');
  });

  it('Expand, Move and Collapse', () => {
    const { run } = setup(T2, `
Sub Test()
  Dim r As Range
  Set r = ActiveDocument.Range(2, 2)
  r.Expand wdWord
  Debug.Print r.Text & "|"
  r.Expand wdParagraph
  Debug.Print r.End
  r.Collapse wdCollapseEnd
  Debug.Print r.Start
  Debug.Print r.Move(wdWord, 1); r.Start
  Set r = ActiveDocument.Content
  r.Collapse wdCollapseEnd
  Debug.Print r.Start
End Sub`);
    expect(run()).toEqual(['Hello |', ' 12 ', ' 12 ', ' 1  19 ', ' 24 ']);
  });

  it('keeps ranges live across edits elsewhere', () => {
    const { run } = setup(T2, `
Sub Test()
  Dim r As Range
  Set r = ActiveDocument.Paragraphs(2).Range
  ActiveDocument.Range(0, 0).InsertBefore "ABC"
  Debug.Print r.Start; Replace(r.Text, vbCr, "|")
End Sub`);
    expect(run()).toEqual([' 15 Second line|']);
  });
});

describe('Find and Replace', () => {
  it('replaces all', () => {
    const { run, text } = setup(T2, `
Sub Test()
  With ActiveDocument.Content.Find
    .Text = "o"
    .Replacement.Text = "0"
    .Execute Replace:=wdReplaceAll
  End With
End Sub`);
    run();
    expect(text()).toBe('Hell0 w0rld\rSec0nd line\r');
  });

  it('supports wildcards with groups', () => {
    const { run, text } = setup(T2, `
Sub Test()
  With ActiveDocument.Content.Find
    .ClearFormatting
    .Text = "([A-Z])([a-z]@)>"
    .Replacement.Text = "\\2\\1"
    .MatchWildcards = True
    .Execute Replace:=wdReplaceAll
  End With
End Sub`);
    run();
    expect(text()).toBe('elloH world\recondS line\r');
  });

  it('loops with Execute and redefines the range', () => {
    const { run } = setup(T2, `
Sub Test()
  Dim r As Range, n As Long
  Set r = ActiveDocument.Content
  With r.Find
    .Text = "l"
    Do While .Execute
      n = n + 1
      r.Collapse wdCollapseEnd
    Loop
  End With
  Debug.Print n
End Sub`);
    expect(run()).toEqual([' 4 ']);
  });

  it('Selection.Find selects the hit', () => {
    const { run } = setup(T2, `
Sub Test()
  Selection.HomeKey wdStory
  With Selection.Find
    .ClearFormatting
    .Text = "line"
    .Forward = True
    .Wrap = wdFindStop
  End With
  Debug.Print Selection.Find.Execute; Selection.Text; Selection.Start
  Debug.Print Selection.Find.Execute
End Sub`);
    expect(run()).toEqual(['TrueLine 19 '.replace('Line', 'line'), 'False']);
  });
});

describe('Selection', () => {
  it('types text and paragraphs', () => {
    const { run, text } = setup(T2, `
Sub Test()
  Selection.HomeKey wdStory
  Selection.TypeText "Start "
  Selection.EndKey wdStory
  Selection.TypeParagraph
  Selection.TypeText "End"
  Debug.Print Selection.Start; Selection.End; Selection.Type
End Sub`);
    expect(run()).toEqual([' 33  33  1 ']);
    expect(text()).toBe('Start Hello world\rSecond line\rEnd\r');
  });

  it('moves and extends', () => {
    const { run } = setup(T2, `
Sub Test()
  Selection.HomeKey wdStory
  Selection.MoveRight wdWord, 1, wdExtend
  Debug.Print Selection.Text & "|"
  Selection.MoveRight wdCharacter, 1
  Debug.Print Selection.Start
  Selection.EndKey wdLine, wdExtend
  Debug.Print Selection.Text = "world" & vbCr
  Selection.MoveLeft wdCharacter, 1, wdExtend
  Debug.Print Selection.Text & "|"
  Selection.MoveDown wdParagraph, 1
  Debug.Print Selection.Start
  Selection.EndKey wdStory
  Debug.Print Selection.Start; Selection.MoveRight(wdCharacter, 1)
  Selection.WholeStory
  Selection.Collapse wdCollapseEnd
  Debug.Print Selection.Start
End Sub`);
    expect(run()).toEqual(['Hello |', ' 6 ', 'True', 'world|', ' 12 ', ' 23  0 ', ' 23 ']);
  });

  it('formats the insertion point for the next typed text', () => {
    const { run } = setup(T2, `
Sub Test()
  Selection.EndKey wdStory
  Selection.Font.Bold = True
  Selection.TypeText "B"
  Selection.Font.Bold = False
  Selection.TypeText "n"
  With ActiveDocument
    Debug.Print .Characters(.Characters.Count - 2).Text; .Characters(.Characters.Count - 2).Bold
    Debug.Print .Characters(.Characters.Count - 1).Text; .Characters(.Characters.Count - 1).Bold
    Debug.Print .Range(0, 5).Bold
  End With
End Sub`);
    expect(run()).toEqual(['B-1 ', 'n 0 ', ' 0 ']);
  });

  it('TypeBackspace and Delete', () => {
    const { run, text } = setup(T2, `
Sub Test()
  Selection.HomeKey wdStory
  Selection.MoveRight wdCharacter, 5
  Selection.TypeBackspace
  Selection.Delete
  Selection.EndKey wdStory
  Debug.Print Selection.Delete
End Sub`);
    expect(run()).toEqual([' 0 ']);
    expect(text()).toBe('Hellworld\rSecond line\r');
  });
});

describe('Formatting and styles', () => {
  it('Font, ParagraphFormat and Style', () => {
    const { run } = setup(T2, `
Sub Test()
  Dim r As Range
  Set r = ActiveDocument.Paragraphs(1).Range
  r.Font.Bold = True
  Debug.Print r.Font.Bold; ActiveDocument.Paragraphs(2).Range.Font.Bold; ActiveDocument.Range(0, 20).Font.Bold
  r.Font.Size = 14
  Debug.Print r.Font.Size
  ActiveDocument.Paragraphs(2).Alignment = wdAlignParagraphCenter
  Debug.Print ActiveDocument.Paragraphs(2).Alignment
  ActiveDocument.Paragraphs(1).Style = ActiveDocument.Styles(wdStyleHeading1)
  Debug.Print ActiveDocument.Paragraphs(1).Style
  Debug.Print ActiveDocument.Paragraphs(2).Style
  r.Font.Name = "Arial"
  Debug.Print r.Font.Name
End Sub`);
    expect(run()).toEqual(['-1  0  9999999 ', ' 14 ', ' 1 ', 'Heading 1', 'Normal', 'Arial']);
  });
});

describe('Tables', () => {
  it('adds a table and addresses cells', () => {
    const { run } = setup(T2, `
Sub Test()
  Dim t As Table
  Set t = ActiveDocument.Tables.Add(ActiveDocument.Paragraphs(2).Range, 2, 3)
  t.Cell(1, 1).Range.Text = "A"
  t.Cell(2, 3).Range.Text = "F"
  Debug.Print ActiveDocument.Tables.Count; t.Rows.Count; t.Columns.Count
  Debug.Print t.Cell(1, 1).Range.Text = "A" & vbCr & Chr(7)
  Debug.Print ActiveDocument.Content.End; Len(ActiveDocument.Content.Text)
  Debug.Print t.Cell(2, 3).Range.Information(wdWithInTable) & " " & ActiveDocument.Paragraphs(1).Range.Information(wdWithInTable)
  t.Rows.Add
  Debug.Print t.Rows.Count
End Sub`);
    expect(run()).toEqual([' 1  2  3 ', 'True', ' 23  31 ', 'True False', ' 3 ']);
  });
});

describe('Bookmarks, variables, properties, fields', () => {
  it('bookmarks follow edits and disappear when their text is replaced', () => {
    const { run } = setup(T2, `
Sub Test()
  ActiveDocument.Bookmarks.Add "bm1", ActiveDocument.Range(6, 11)
  Debug.Print ActiveDocument.Bookmarks("bm1").Range.Text
  ActiveDocument.Range(0, 0).InsertBefore "XX"
  Debug.Print ActiveDocument.Bookmarks("bm1").Start
  ActiveDocument.Bookmarks("bm1").Range.Text = "there"
  Debug.Print ActiveDocument.Bookmarks.Exists("bm1")
End Sub`);
    expect(run()).toEqual(['world', ' 8 ', 'False']);
  });

  it('variables', () => {
    const { run, ctx } = setup(T2, `
Sub Test()
  ActiveDocument.Variables("x").Value = "42"
  Debug.Print ActiveDocument.Variables("x").Value; ActiveDocument.Variables.Count
  On Error Resume Next
  Debug.Print ActiveDocument.Variables("nope").Value
  Debug.Print Err.Number
End Sub`);
    expect(run()).toEqual(['42 1 ', ' 5825 ']);
    expect(ctx.wd.variables.get('x')).toBe('42');
  });

  it('document properties', () => {
    const { run, ctx } = setup(T2, `
Sub Test()
  ActiveDocument.CustomDocumentProperties.Add "Client", False, msoPropertyTypeString, "ACME"
  Debug.Print ActiveDocument.CustomDocumentProperties("Client")
  ActiveDocument.BuiltInDocumentProperties("Title") = "My Title"
  Debug.Print ActiveDocument.BuiltInDocumentProperties("Title").Value
  Debug.Print ActiveDocument.BuiltInDocumentProperties(wdPropertyWords)
End Sub`);
    expect(run()).toEqual(['ACME', 'My Title', ' 4 ']);
    expect(ctx.wd.props.title).toBe('My Title');
  });

  it('DOCVARIABLE field', () => {
    const { run } = setup(T2, `
Sub Test()
  ActiveDocument.Variables.Add "who", "Ada"
  Dim f As Field
  Set f = ActiveDocument.Fields.Add(ActiveDocument.Range(0, 0), wdFieldEmpty, "DOCVARIABLE who", False)
  Debug.Print f.Result.Text; ActiveDocument.Fields.Count
  ActiveDocument.Variables("who").Value = "Grace"
  ActiveDocument.Fields.Update
  Debug.Print f.Result.Text
End Sub`);
    expect(run()).toEqual(['Ada 1 ', 'Grace']);
  });
});

describe('Document and Application', () => {
  it('undo restores content', () => {
    const { run, text } = setup(T2, `
Sub Test()
  ActiveDocument.Content.InsertAfter "X"
  Debug.Print ActiveDocument.Undo
End Sub`);
    expect(run()).toEqual(['True']);
    expect(text()).toBe('Hello world\rSecond line\r');
  });

  it('Documents collection, Add and Close', () => {
    const { run, app } = setup(T2, `
Sub Test()
  Dim d As Document
  Set d = Documents.Add
  Debug.Print Documents.Count; d.Name = ActiveDocument.Name
  d.Content.Text = "new"
  d.Close wdDoNotSaveChanges
  Debug.Print Documents.Count
  Debug.Print Application.Name; Len(ThisDocument.Name) > 0
End Sub`);
    expect(run()).toEqual([' 2 True', ' 1 ', 'Microsoft WordTrue']);
    expect(app.docs.length).toBe(1);
  });

  it('Application.Run, CleanString and unit conversion', () => {
    const { run } = setup(T2, `
Function Twice(x)
  Twice = x * 2
End Function
Sub Test()
  Debug.Print Application.Run("Twice", 21)
  Debug.Print CleanString("a" & vbCr & Chr(7)) = "a" & vbCr
  Debug.Print InchesToPoints(1); CentimetersToPoints(2.54)
End Sub`);
    expect(run()).toEqual([' 42 ', 'True', ' 72  72 ']);
  });

  it('fires Document_Open and AutoOpen', () => {
    const out: string[] = [];
    const app = new WordApp({ msgBox: () => 1, inputBox: () => '', debugPrint: (t) => out.push(t.trim()) });
    const wd = new WordDocument(docFromText('x'));
    wd.vba = {
      name: 'Project', raw: null, dirty: true, modules: [
        { name: 'ThisDocument', type: 'document', code: 'Private Sub Document_Open()\n  Debug.Print "open " & Me.Paragraphs.Count\nEnd Sub' },
        { name: 'Module1', type: 'standard', code: 'Sub AutoOpen()\n  Debug.Print "auto"\nEnd Sub' },
      ],
    };
    app.addDocument(wd);
    expect(out).toEqual(['open 1', 'auto']);
  });

  it('reports runtime errors with Word error numbers', () => {
    const { run } = setup(T2, `
Sub Test()
  Dim x
  x = ActiveDocument.Bookmarks("missing").Range.Text
End Sub`);
    expect(() => run()).toThrow(/5941/);
  });

  it('runs the macro of the POI SimpleMacro.docm sample', () => {
    const wd = readDocx(readFileSync(FX + 'poi/SimpleMacro.docm'));
    const app = new WordApp({ msgBox: () => 1, inputBox: () => '' });
    const ctx = app.addDocument(wd, { fireEvents: false });
    const macros = app.listMacros(ctx);
    expect(macros.length).toBeGreaterThan(0);
    for (const m of macros) app.runMacro(`${m.module}.${m.name}`);
    expect(ctx.main.map.text(0, ctx.main.map.length)).toContain('This is a macro word processing document');
  });
});

describe('Recorded-macro patterns', () => {
  it('headers and footers through SeekView and Sections', () => {
    const { run, ctx } = setup(T2, `
Sub Test()
  If ActiveWindow.View.SplitSpecial <> wdPaneNone Then ActiveWindow.Panes(2).Close
  ActiveWindow.ActivePane.View.Type = wdPrintView
  ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
  Selection.TypeText Text:="My header"
  Debug.Print Selection.StoryType
  ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
  Debug.Print Selection.StoryType
  ActiveDocument.Sections(1).Footers(wdHeaderFooterPrimary).Range.Text = "Footer text"
  Debug.Print ActiveDocument.Sections(1).Headers(wdHeaderFooterPrimary).Range.Text
  Debug.Print ActiveDocument.Sections.Count
End Sub`);
    expect(run()).toEqual([' 7 ', ' 1 ', 'My header\r', ' 1 ']);
    expect(ctx.wd.footers.default!.textContent).toBe('Footer text');
  });

  it('page setup and breaks', () => {
    const { run, ctx } = setup(T2, `
Sub Test()
  With ActiveDocument.PageSetup
    .TopMargin = CentimetersToPoints(2)
    .Orientation = wdOrientLandscape
  End With
  Debug.Print Round(ActiveDocument.PageSetup.TopMargin, 1); ActiveDocument.PageSetup.Orientation
  Selection.HomeKey wdStory
  Selection.EndKey wdLine
  Selection.InsertBreak wdPageBreak
  Debug.Print InStr(ActiveDocument.Content.Text, Chr(12)); ActiveDocument.ComputeStatistics(wdStatisticPages)
  ActiveDocument.Paragraphs(2).Range.InsertBreak wdSectionBreakNextPage
  Debug.Print ActiveDocument.Sections.Count
End Sub`);
    expect(run()).toEqual([' 56.7  1 ', ' 12  2 ', ' 2 ']);
    expect(ctx.wd.section.orientation).toBe('landscape');
  });

  it('copy, paste and FormattedText keep formatting', () => {
    const { run, text } = setup(T2, `
Sub Test()
  ActiveDocument.Range(0, 5).Bold = True
  ActiveDocument.Range(0, 5).Copy
  Selection.EndKey wdStory
  Selection.Paste
  Debug.Print Selection.Start
  Dim r As Range
  Set r = ActiveDocument.Paragraphs(2).Range
  r.Collapse wdCollapseStart
  r.FormattedText = ActiveDocument.Paragraphs(1).Range.FormattedText
  Debug.Print ActiveDocument.Paragraphs.Count; ActiveDocument.Paragraphs(2).Range.Characters(1).Bold; r.Text = ActiveDocument.Paragraphs(1).Range.Text
End Sub`);
    expect(run()).toEqual([' 28 ', ' 3 -1 True']);
    expect(text()).toBe('Hello world\rHello world\rSecond lineHello\r');
  });

  it('lists', () => {
    const { run } = setup('a\nb\nc', `
Sub Test()
  ActiveDocument.Range(0, 4).ListFormat.ApplyNumberDefault
  Debug.Print ActiveDocument.Paragraphs(1).Range.ListFormat.ListType; ActiveDocument.Paragraphs(2).Range.ListFormat.ListString
  Debug.Print ActiveDocument.ListParagraphs.Count; ActiveDocument.Paragraphs(3).Range.ListFormat.ListType
  ActiveDocument.Paragraphs(1).Range.ListFormat.RemoveNumbers
  Debug.Print ActiveDocument.ListParagraphs.Count
End Sub`);
    expect(run()).toEqual([' 3 2.', ' 2  0 ', ' 1 ']);
  });

  it('styles collection and paragraph iteration', () => {
    const { run } = setup('one\ntwo\nthree', `
Sub Test()
  Dim p As Paragraph, s As Style, n As Long
  Set s = ActiveDocument.Styles.Add("Fancy", wdStyleTypeParagraph)
  s.Font.Italic = True
  s.BaseStyle = "Normal"
  For Each p In ActiveDocument.Paragraphs
    n = n + 1
    If n Mod 2 = 1 Then p.Style = "Fancy"
  Next
  Debug.Print ActiveDocument.Paragraphs(3).Style; ActiveDocument.Paragraphs(3).Range.Italic; ActiveDocument.Paragraphs(2).Range.Italic
End Sub`);
    expect(run()).toEqual(['Fancy-1  0 ']);
  });
});

describe('UserForms', () => {
  it('loads the designed controls and runs their events like Word', async () => {
    const { splitAttributes } = await import('../src/core/vba/ovba');
    const wd = readDocx(new Uint8Array(readFileSync(FX + 'userform-oletools.docm')));
    const form = wd.vba!.modules.find((m) => m.name === 'UserFormTEST1')!;
    form.code = splitAttributes(form.code).attrs.join('\r\n') + '\r\n' + `
Private Sub UserForm_Initialize()
  Debug.Print "init " & TextBox1.Value & " " & Label1.Caption & " " & CheckBox1.Value & " " & Me.Caption
  ComboBox1.AddItem "elma"
  ComboBox1.AddItem "armut"
  ListBox1.List = Array("a", "b", "c")
  Frame1.TextBox2.Value = "frame"
End Sub
Private Sub TextBox1_Change()
  Debug.Print "change " & TextBox1.Text
End Sub
Private Sub OptionButton1_Click()
  Debug.Print "option " & OptionButton1.Value
End Sub
Private Sub CommandButton1_Click()
  Debug.Print "ok " & ListBox1.Value & " " & ListBox1.ListIndex & " " & ListBox1.ListCount & " " & TextBox2.Text
  Me.Hide
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
  Debug.Print "qc " & CloseMode
End Sub
Private Sub UserForm_Terminate()
  Debug.Print "term"
End Sub
`;
    wd.vba!.modules.push({ name: 'Module9', type: 'standard', code: `
Sub Test()
  UserFormTEST1.Show
  Debug.Print "after " & UserFormTEST1.TextBox1.Value & " " & UserFormTEST1.Controls.Count
  Unload UserFormTEST1
  Debug.Print UserFormTEST1.TextBox1.Value
  Dim c As Object
  Set c = UserFormTEST1.Controls.Add("Forms.CommandButton.1", "btnNew")
  c.Caption = "Yeni"
  Debug.Print UserFormTEST1.btnNew.Caption & " " & TypeName(c)
  UserFormTEST1.ComboBox1.ListIndex = 1
  Debug.Print UserFormTEST1.ComboBox1.Value
End Sub` });
    wd.vba!.dirty = true;
    const out: string[] = [];
    const shown: any[] = [];
    const host: WordAppHost = {
      msgBox: () => 1, inputBox: () => '', debugPrint: (t) => out.push(t.replace(/\r?\n$/, '')),
      showUserForm: (f, modal) => {
        shown.push(f.state());
        const events = [
          { control: 'TextBox1', event: 'Change', value: 'yeni' },
          { control: 'OptionButton1', event: 'Click', value: true },
          { control: 'ListBox1', event: 'Click', listIndex: 1 },
          { control: 'CommandButton1', event: 'Click' },
        ];
        expect(modal).toBe(true);
        while (f.visible && events.length) f.uiEvent(events.shift()!);
        expect(f.takeUpdates().controls.map((c) => c.name).sort()).toEqual(['ListBox1', 'OptionButton1', 'TextBox1']);
      },
    };
    const app = new WordApp(host, { lang: 'en' });
    app.addDocument(wd, { fireEvents: false });
    app.runMacro('Module9.Test');
    expect(out).toEqual([
      'init heyhey Label1-test True UserForm1_capt',
      'change yeni',
      'option True',
      'ok b 1 3 frame',
      'after yeni 18',
      'qc 1',
      'term',
      'init heyhey Label1-test True UserForm1_capt',
      'heyhey',
      'Yeni CommandButton',
      'armut',
    ]);
    const st = shown[0];
    expect(st.caption).toBe('UserForm1_capt');
    expect(Math.round(st.width)).toBe(419);
    const tb = st.controls.find((c: any) => c.name === 'TextBox1');
    expect([tb.type, Math.round(tb.left), Math.round(tb.top), tb.value, tb.font.name]).toEqual(['TextBox', 138, 24, 'heyhey', 'Tahoma']);
    expect(st.controls.find((c: any) => c.name === 'Frame1').children[0].value).toBe('frame');
  });
});

describe('Normal project and application events', () => {
  function normalTemplate(modules: { name: string; type: 'standard' | 'class' | 'document'; code: string }[]) {
    const normal = new WordDocument(docFromText(''));
    normal.isTemplate = true;
    normal.vba = { name: 'Normal', raw: null, dirty: true, modules: [{ name: 'ThisDocument', type: 'document', code: '' }, ...modules] };
    return normal;
  }

  it('keeps one Normal project: its module variables are shared by every document', () => {
    const out: string[] = [];
    const normal = normalTemplate([{ name: 'NewMacros', type: 'standard', code: 'Public Counter As Long\nSub Bump()\n  Counter = Counter + 1\n  Debug.Print "c=" & Counter\nEnd Sub' }]);
    const app = new WordApp({ msgBox: () => 1, inputBox: () => '', debugPrint: (t) => out.push(t.trim()) }, { lang: 'en', normal });
    app.runMacro('Bump', [], null);
    const a = app.addDocument(new WordDocument(docFromText('a')), { fireEvents: false });
    app.runMacro('Bump', [], a);
    const b = app.addDocument(new WordDocument(docFromText('b')), { fireEvents: false });
    app.runMacro('Bump', [], b);
    app.runMacro('NewMacros.Bump', [], a);
    expect(out).toEqual(['c=1', 'c=2', 'c=3', 'c=4']);
    // editing the Normal project starts it again (as Reset does in the VBE)
    app.invalidateMacros();
    app.runMacro('Bump', [], b);
    expect(out[out.length - 1]).toBe('c=1');
  });

  it('raises Application events in a WithEvents class (with ByRef Cancel)', () => {
    const out: string[] = [];
    const normal = normalTemplate([
      { name: 'EventClass', type: 'class', code: `
Public WithEvents App As Word.Application
Private blocked As Boolean
Private Sub App_NewDocument(ByVal Doc As Document)
  Debug.Print "new " & Doc.Name
End Sub
Private Sub App_DocumentChange()
  Debug.Print "change " & ActiveDocument.Name
End Sub
Private Sub App_WindowActivate(ByVal Doc As Document, ByVal Wn As Window)
  Debug.Print "activate " & Doc.Name
End Sub
Private Sub App_DocumentBeforeClose(ByVal Doc As Document, Cancel As Boolean)
  Debug.Print "beforeclose " & Doc.Name
  If Not blocked Then blocked = True: Cancel = True
End Sub
Private Sub App_DocumentBeforeSave(ByVal Doc As Document, SaveAsUI As Boolean, Cancel As Boolean)
  Debug.Print "beforesave " & Doc.Name & " " & SaveAsUI
  Cancel = True
End Sub
Private Sub App_DocumentBeforePrint(ByVal Doc As Document, Cancel As Boolean)
  Debug.Print "beforeprint"
  Cancel = True
End Sub
Private Sub App_Quit()
  Debug.Print "quit"
End Sub` },
      { name: 'Startup', type: 'standard', code: `
Public X As EventClass
Sub AutoExec()
  Set X = New EventClass
  Set X.App = Application
End Sub
Sub PrintIt()
  ActiveDocument.PrintOut
End Sub` },
    ]);
    let printed = 0;
    let quitCalled = 0;
    const app = new WordApp({ msgBox: () => 1, inputBox: () => '', debugPrint: (t) => out.push(t.trim()), print: () => { printed++; }, quit: () => { quitCalled++; } }, { lang: 'en', normal });
    app.fireAutoExec();
    const d1 = app.newDocument();
    const d2 = app.newDocument();
    expect(out.splice(0)).toEqual(['new Document1', 'activate Document1', 'change Document1', 'new Document2', 'activate Document2', 'change Document2']);
    app.activate(d1);
    expect(out.splice(0)).toEqual(['activate Document1', 'change Document1']);
    app.activate(d2);
    out.length = 0;
    // the first close is cancelled by the handler: Word reports "Command failed" (4198)
    expect(() => app.closeDocument(d2, 0)).toThrow(/4198|Command failed/);
    expect(app.docs).toContain(d2);
    expect(app.saveDocument(d1, 'never.docx', null)).toBe(false);
    app.runMacro('PrintIt', [], d1);
    expect(printed).toBe(0);
    expect(out.splice(0)).toEqual(['beforeclose Document2', 'beforesave Document1 False', 'beforeprint']);
    app.quit(0);
    expect(out).toEqual(['beforeclose Document2', 'activate Document1', 'change Document1', 'beforeclose Document1', 'quit']);
    expect(quitCalled).toBe(1);
  });

  it('a class can handle the events of UserForm controls it holds WithEvents', async () => {
    const { splitAttributes } = await import('../src/core/vba/ovba');
    const wd = readDocx(new Uint8Array(readFileSync(FX + 'userform-oletools.docm')));
    const form = wd.vba!.modules.find((m) => m.name === 'UserFormTEST1')!;
    form.code = splitAttributes(form.code).attrs.join('\r\n') + '\r\n' + `
Private h As BtnHandler
Private Sub UserForm_Initialize()
  Set h = New BtnHandler
  Set h.Btn = CommandButton1
  Set h.Txt = TextBox1
End Sub
Private Sub CommandButton1_Click()
  Debug.Print "form click"
  Me.Hide
End Sub
`;
    wd.vba!.modules.push({ name: 'BtnHandler', type: 'class', code: `
Public WithEvents Btn As MSForms.CommandButton
Public WithEvents Txt As MSForms.TextBox
Private Sub Btn_Click()
  Debug.Print "class click " & Btn.Name
End Sub
Private Sub Txt_Change()
  Debug.Print "class change " & Txt.Text
End Sub
Private Sub Txt_Enter()
  Debug.Print "class enter (never: container event)"
End Sub` });
    wd.vba!.modules.push({ name: 'Module9', type: 'standard', code: 'Sub Test()\n  UserFormTEST1.Show\n  Debug.Print "after"\nEnd Sub' });
    wd.vba!.dirty = true;
    const out: string[] = [];
    const app = new WordApp({
      msgBox: () => 1, inputBox: () => '', debugPrint: (t) => out.push(t.replace(/\r?\n$/, '')),
      showUserForm: (f) => {
        const events = [
          { control: 'TextBox1', event: 'Enter' },
          { control: 'TextBox1', event: 'Change', value: 'x' },
          { control: 'CommandButton1', event: 'Click' },
        ];
        while (f.visible && events.length) f.uiEvent(events.shift()!);
      },
    }, { lang: 'en' });
    app.addDocument(wd, { fireEvents: false });
    app.runMacro('Module9.Test');
    expect(out).toEqual(['class change x', 'form click', 'class click CommandButton1', 'after']);
  });
});
