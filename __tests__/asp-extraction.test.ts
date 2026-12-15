import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { CodeGraph } from '../src';
import { extractFromSource } from '../src/extraction';
import { detectLanguage, isSourceFile, loadAllGrammars } from '../src/extraction/grammars';
import { buildAspSource, readAspPage } from '../src/extraction/asp-extractor';
import type { Node } from '../src/types';

beforeAll(async () => {
  await loadAllGrammars();
});

describe('Classic ASP / VBScript detection', () => {
  it('reads .asp and .asa as ASP and .vbs as VBScript', () => {
    expect(detectLanguage('default.asp')).toBe('asp');
    expect(detectLanguage('global.asa')).toBe('asp');
    expect(detectLanguage('tools/cleanup.vbs')).toBe('vbscript');
    expect(isSourceFile('default.asp')).toBe(true);
    expect(isSourceFile('script.vbs')).toBe(true);
  });

  it('reads an .inc as ASP only when it holds ASP server code and no PHP', () => {
    expect(detectLanguage('inc/db.inc', '<%\nFunction GetDb()\nEnd Function\n%>')).toBe('asp');
    expect(detectLanguage('inc/db.inc', '<script language="VBScript" runat="server">\nSub A()\nEnd Sub\n</script>')).toBe('asp');
    expect(detectLanguage('inc/db.inc', '<?php function db() {} ?>')).toBe('php');
    expect(detectLanguage('inc/header.inc', '<div class="header"></div>')).toBe('php');
    expect(detectLanguage('inc/db.inc', '<% x %>', { '.inc': 'php' })).toBe('php');
  });
});

describe('ASP page splitting', () => {
  it('keeps server code on its page line and maps columns back onto the page', () => {
    const page = [
      '<html>',                         // 1
      '<% Dim a',                       // 2
      '   a = 1 %>',                    // 3
      '<p><%= Greet(a) %></p>',         // 4
      '<% If a Then %><b>x</b><% End If %>', // 5
    ].join('\n');
    const { code } = readAspPage(page);
    const { text, map } = buildAspSource(page, code);
    const lines = text.split('\n');
    // Line 2 of the page is line 2 of the code.
    expect(lines[1]).toBe(' Dim a');
    expect(map[1]).toEqual({ line: 1, shift: 2 });
    expect(lines[3]).toBe('Response.Write( Greet(a) )');
    // `Greet` sits at column 8 of the page and at column 16 of the code.
    expect(lines[3]!.indexOf('Greet') + map[3]!.shift).toBe(page.split('\n')[3]!.indexOf('Greet'));
    // Two blocks on one page line become two lines, both mapped to page line 5.
    expect(lines.slice(4, 6).map((l) => l.trim())).toEqual(['If a Then', 'End If']);
    expect(map[4]!.line).toBe(4);
    expect(map[5]!.line).toBe(4);
  });

  it('skips browser scripts, JScript, and directives; reads includes', () => {
    const page = [
      '<%@ Language="VBScript" CodePage="65001" %>',
      '<!--#include file="inc/a.inc"-->',
      '<!-- #include virtual="/shared/b.asp" -->',
      '<script>function browser() {}</script>',
      '<script runat="server" language="JScript">function s() {}</script>',
      '<script language="VBScript" runat="server">Sub S()\nEnd Sub</script>',
    ].join('\n');
    const { code, includes } = readAspPage(page);
    expect(includes.map((i) => i.path)).toEqual(['inc/a.inc', '/shared/b.asp']);
    expect(code.map((c) => c.text.trim())).toEqual(['Sub S()\nEnd Sub']);
  });

  it('reads nothing from a JScript page but its includes', () => {
    const { code, includes } = readAspPage('<%@ Language="JScript" %>\n<!--#include file="x.inc"-->\n<% var a = 1; %>');
    expect(code).toEqual([]);
    expect(includes).toHaveLength(1);
  });
});

describe('ASP extraction', () => {
  const PAGE = `<%@ Language="VBScript" %>
<!--#include file="inc/lib.inc"-->
<html><body>
<% Dim user, rs
   user = GetUser(Request("id"))
   Set rs = conn.Execute("select 1")
   Response.Write rs("name") %>
<h1><%= FormatName(user) %></h1>
<% If user.IsAdmin Then %>
  <p>admin</p>
<% Else
     ShowLogin
   End If %>
<script runat="server" language="VBScript">
Sub ShowLogin()
  LogVisit "login"
End Sub
</script>
</body></html>
`;

  const result = () => extractFromSource('default.asp', PAGE);
  const named = (nodes: Node[], kind: string, name: string) => nodes.find((n) => n.kind === kind && n.name === name);

  it('places symbols on their page lines', () => {
    const { nodes, errors } = result();
    expect(errors).toEqual([]);
    const file = nodes.find((n) => n.kind === 'file')!;
    expect(file.language).toBe('asp');
    expect(file.endLine).toBe(PAGE.split('\n').length);
    expect(named(nodes, 'function', 'ShowLogin')).toMatchObject({ startLine: 15, endLine: 17, language: 'asp' });
    expect(named(nodes, 'variable', 'user')).toMatchObject({ startLine: 4 });
    expect(named(nodes, 'import', 'inc/lib.inc')).toMatchObject({ startLine: 2 });
  });

  it('reads calls with and without parentheses, and leaves out intrinsics and variable reads', () => {
    const refs = result().unresolvedReferences;
    const calls = refs.filter((r) => r.referenceKind === 'calls').map((r) => `${r.referenceName}@${r.line}`).sort();
    // `Request(...)`, `Response.Write` and `rs("name")` are no calls.
    expect(calls).toEqual(['FormatName@8', 'GetUser@5', 'LogVisit@16', 'ShowLogin@12', 'conn.Execute@6'].sort());
    expect(refs.every((r) => r.language === 'asp')).toBe(true);
    expect(refs.find((r) => r.referenceKind === 'imports')).toMatchObject({ referenceName: 'inc/lib.inc', line: 2 });
  });

  it('reads VBScript classes, members and calls in a .vbs file', () => {
    const { nodes, unresolvedReferences } = extractFromSource('tools/widget.vbs', `Option Explicit
Const MAX_ITEMS = 10
Class Widget
  Private m_size
  Public Name
  Public Property Get Size : Size = m_size : End Property
  Public Property Let Size(v)
    m_size = v
  End Property
  Public Sub Run(a, b)
    Helper a
  End Sub
  Private Function [Select](q)
    [Select] = q
  End Function
End Class
Function Helper(x)
  Dim arr(3)
  arr(0) = x
  Helper = arr(0)
End Function
Set w = New Widget
w.Run 1, 2
`);
    expect(named(nodes, 'class', 'Widget')).toBeDefined();
    expect(named(nodes, 'field', 'm_size')).toMatchObject({ visibility: 'private' });
    expect(named(nodes, 'field', 'Name')).toMatchObject({ visibility: 'public' });
    expect(nodes.filter((n) => n.kind === 'method' && n.name === 'Size')).toHaveLength(2);
    expect(named(nodes, 'method', 'Run')).toBeDefined();
    expect(named(nodes, 'method', 'Select')).toMatchObject({ visibility: 'private' });
    expect(named(nodes, 'function', 'Helper')).toMatchObject({ signature: 'Function Helper(x)' });
    expect(named(nodes, 'constant', 'MAX_ITEMS')).toBeDefined();
    const refs = unresolvedReferences.map((r) => `${r.referenceKind}:${r.referenceName}`).sort();
    // `arr(0)` reads the array Helper declares.
    expect(refs).toEqual(['calls:Helper', 'calls:w.Run', 'instantiates:Widget']);
  });

  it('reads a call written after an operator', () => {
    // The grammar parses `a & Foo(x)` as `(a & Foo)(x)`: the callee is the right-most operand.
    const { unresolvedReferences } = extractFromSource('ops.vbs', [
      'Dim rs',
      'If y = Baz(x) Then q = 1',
      'd = "a" & rs("f") & Qux(1)',
      'e = x And Zed(1) Or Ack(2)',
      'Response.Write "<b>" & Name(id) & "</b>"',
      'c = 1 + obj.Meth(x)',
      't = "a" & Easp.Str.Trim(x)',
      'n = Not Foo(x)',
    ].join('\n'));
    const calls = unresolvedReferences.filter((r) => r.referenceKind === 'calls').map((r) => `${r.referenceName}@${r.line}`).sort();
    expect(calls).toEqual(['Ack@4', 'Baz@2', 'Easp.Str.Trim@7', 'Foo@8', 'Name@5', 'Qux@3', 'Zed@4', 'obj.Meth@6'].sort());
  });
});

describe('ASP includes and calls across files', () => {
  const graphs: CodeGraph[] = [];
  const dirs: string[] = [];
  afterEach(() => {
    for (const cg of graphs.splice(0)) cg.close();
    for (const dir of dirs.splice(0)) fs.rmSync(dir, { recursive: true, force: true });
  });

  it('links an include to the file it names and a page call to the included procedure', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'cg-asp-'));
    dirs.push(dir);
    const write = (rel: string, text: string) => {
      fs.mkdirSync(path.dirname(path.join(dir, rel)), { recursive: true });
      fs.writeFileSync(path.join(dir, rel), text);
    };
    write('site/inc/Users.inc', '<%\nFunction GetUser(id)\n  GetUser = id\nEnd Function\n%>\n');
    // An include with no server code is not read as ASP, and must still link.
    write('site/inc/header.inc', '<div class="header">Site</div>\n');
    write('site/shared/format.asp', '<%\nFunction FormatName(n)\n  FormatName = n\nEnd Function\n%>\n');
    write('site/admin/default.asp', [
      '<!--#include file="../inc/users.inc"-->',
      '<!--#include virtual="/shared/format.asp"-->',
      '<!--#include file="missing.inc"-->',
      '<!--#include file="../inc/header.inc"-->',
      '<% Dim u : u = getuser(1) %>',
      '<%= FormatName(u) %>',
    ].join('\n'));
    // A same-named function elsewhere must not take the call.
    write('other/legacy.vbs', 'Function GetUserName(id)\nEnd Function\n');

    const cg = CodeGraph.initSync(dir);
    graphs.push(cg);
    await cg.indexAll();

    const page = cg.getNodesInFile('site/admin/default.asp').find((n) => n.kind === 'file')!;
    const imported = cg.getOutgoingEdges(page.id)
      .filter((e) => e.kind === 'imports')
      .map((e) => cg.getNode(e.target)!.filePath)
      .sort();
    // `../inc/users.inc` matches `Users.inc` whatever the case; `/shared/…` is
    // under the `site/` web root; `missing.inc` names no file and links nothing.
    expect(imported).toEqual(['site/inc/Users.inc', 'site/inc/header.inc', 'site/shared/format.asp']);

    const callersOf = (name: string) => {
      const fn = cg.getNodesByName(name).find((n) => n.kind === 'function')!;
      expect(fn, name).toBeDefined();
      return cg.getCallers(fn.id).map(({ node }) => node.filePath);
    };
    expect(callersOf('GetUser')).toEqual(['site/admin/default.asp']);
    expect(callersOf('FormatName')).toEqual(['site/admin/default.asp']);
  });

  it('calls the method of the class a variable is Set to, across included files', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'cg-asp-'));
    dirs.push(dir);
    const write = (rel: string, text: string) => {
      fs.mkdirSync(path.dirname(path.join(dir, rel)), { recursive: true });
      fs.writeFileSync(path.join(dir, rel), text);
    };
    const cls = (name: string) => `<%\nClass ${name}\n  Public Function Pick(id)\n  End Function\n  Public Sub Save\n  End Sub\nEnd Class\n%>\n`;
    write('inc/page.asp', cls('cls_page'));
    write('inc/customer.asp', cls('cls_customer'));
    write('inc/regex.asp', '<%\nClass cls_regex\n  Public Function Execute(s)\n  End Function\nEnd Class\n%>\n');
    // `begin` builds the globals, `process` uses them; only the page includes both.
    write('inc/begin.asp', '<%\nDim selectedPage, rs, re\nSet selectedPage = New cls_page\nSet rs = Server.CreateObject("ADODB.Recordset")\nSet re = New RegExp\n%>\n');
    write('inc/process.asp', [
      '<%',
      'selectedPage.pick 1',
      'With selectedPage',
      '  .Save',
      'End With',
      'rs.Save',
      'Set m = re.Execute("x")',
      'Sub Local',
      '  Dim c : Set c = New cls_customer',
      '  c.Pick 2',
      'End Sub',
      '%>',
    ].join('\n'));
    write('default.asp', [
      '<!--#include file="inc/page.asp"-->',
      '<!--#include file="inc/customer.asp"-->',
      '<!--#include file="inc/regex.asp"-->',
      '<!--#include file="inc/begin.asp"-->',
      '<!--#include file="inc/process.asp"-->',
    ].join('\n'));

    const cg = CodeGraph.initSync(dir);
    graphs.push(cg);
    await cg.indexAll();

    const callsFrom = (file: string) => {
      const ids = new Set(cg.getNodesInFile(file).map((n) => n.id));
      const out: string[] = [];
      for (const id of ids) {
        for (const e of cg.getOutgoingEdges(id)) {
          if (e.kind !== 'calls') continue;
          const t = cg.getNode(e.target)!;
          out.push(`${t.qualifiedName}@${e.line}`);
        }
      }
      return out.sort();
    };
    // `rs` is an ADODB object and `re` a VBScript RegExp: neither calls a project method.
    expect(callsFrom('inc/process.asp')).toEqual(['cls_customer::Pick@10', 'cls_page::Pick@2', 'cls_page::Save@4']);
  });

  it('never links a bare name to another class\'s method', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'cg-asp-'));
    dirs.push(dir);
    const write = (rel: string, text: string) => {
      fs.mkdirSync(path.dirname(path.join(dir, rel)), { recursive: true });
      fs.writeFileSync(path.join(dir, rel), text);
    };
    // A string helper class whose methods are named like VBScript's own functions.
    write('lib/str.asp', [
      '<%',
      'Class EasyStr',
      '  Private tpl',
      '  Public Sub Show',
      '    tpl "top", 0',
      '  End Sub',
      '  Public Function Len(s)',
      '  End Function',
      '  Public Function Trim(s)',
      '    Trim = Len(s)',
      '  End Function',
      '  Public Function Pad(s)',
      '    Pad = Me.Trim(s)',
      '  End Function',
      '  Public Function IIF(c, a, b)',
      '  End Function',
      '  Public Function Form(k)',
      '  End Function',
      'End Class',
      '%>',
    ].join('\n'));
    write('lib/util.asp', '<%\nDim RS\nFunction IIF(c, a, b)\nEnd Function\nSub Db_Open(sql)\nEnd Sub\n%>\n');
    // A copy of the helper in a page that is not included: the included one is called.
    write('old/util.asp', '<%\nSub Db_Open(sql)\nEnd Sub\n%>\n');
    write('page.asp', [
      '<!--#include file="lib/str.asp"-->',
      '<!--#include file="lib/util.asp"-->',
      '<%',
      'Function Clean(s)',
      '  Clean = Trim(Len(s))',
      '  t = IIF(s, "a", "b")',
      '  k = Request.Form("k")',
      '  call db_open("select 1")',
      '  n = RS("name")',
      'End Function',
      'Response.Write Clean("x")',
      '%>',
    ].join('\n'));

    const cg = CodeGraph.initSync(dir);
    graphs.push(cg);
    await cg.indexAll();

    const callsFrom = (file: string) => {
      const out: string[] = [];
      for (const n of cg.getNodesInFile(file)) {
        for (const e of cg.getOutgoingEdges(n.id)) {
          if (e.kind === 'calls') out.push(`${n.name}->${cg.getNode(e.target)!.qualifiedName}`);
        }
      }
      return out.sort();
    };
    // `Trim` and `Len` on the page are VBScript's, `IIF` the page procedure and
    // `Request.Form` ASP's own; inside the class they are its own members.
    // VBScript ignores case: `db_open` calls `Db_Open`.
    expect(callsFrom('page.asp')).toEqual(['Clean->Db_Open', 'Clean->IIF', 'page.asp->Clean']);
    const clean = cg.getNodesInFile('page.asp').find((n) => n.name === 'Clean')!;
    const dbOpen = cg.getOutgoingEdges(clean.id).map((e) => cg.getNode(e.target)!).find((n) => n.name === 'Db_Open')!;
    expect(dbOpen.filePath).toBe('lib/util.asp');

    // A page whose include is broken: the copy nearest it in the tree, not the first by name.
    write('zone/lib/util.asp', '<%\nSub Db_Open(sql)\nEnd Sub\n%>\n');
    write('zone/sub/moved.asp', '<!--#include file="../../gone/util.asp"-->\n<%\nSub Go\n  Db_Open "x"\nEnd Sub\n%>\n');
    await cg.sync();
    const go = cg.getNodesInFile('zone/sub/moved.asp').find((n) => n.name === 'Go')!;
    expect(cg.getOutgoingEdges(go.id).map((e) => cg.getNode(e.target)!.filePath)).toEqual(['zone/lib/util.asp']);
    expect(callsFrom('lib/str.asp')).toEqual(['Pad->EasyStr::Trim', 'Trim->EasyStr::Len']);
  });
});
