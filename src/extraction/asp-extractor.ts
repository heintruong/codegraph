import { Node, Edge, ExtractionResult, Language, UnresolvedReference } from '../types';
import { generateNodeId } from './tree-sitter-helpers';

/**
 * AspExtractor — Classic ASP pages (`.asp`), `global.asa`, and the `.inc` files
 * pages include.
 *
 * A page is HTML with VBScript server code in `<% … %>` blocks, `<%= expr %>`
 * output blocks and `<script runat="server">` elements. The server code is cut
 * out into one VBScript source, each block starting on a line of its own (so
 * `<% If x Then %> … <% End If %>` reads as one `If`), and kept on its page line
 * wherever two blocks do not share a line. That source is read by the vbscript
 * grammar's extractor, and every position in the result is mapped back onto
 * the page.
 *
 * `<!--#include file="x.inc"-->` and `<!--#include virtual="/x.inc"-->` become
 * imports of the included file. An include is textual, so the included file's
 * procedures are the page's own: resolution links a page's calls to them by
 * name, as it links a PHP file's calls to the functions of the files it
 * includes.
 *
 * Not read: JScript server code (a `<%@ Language="JScript" %>` page, a
 * `<script runat="server" language="JScript">`), and calls made through a
 * string (`Execute`, `Eval`, `GetRef`).
 */

/** The include path of an ASP import: `virtual:` paths start at the web root. */
export const ASP_VIRTUAL_INCLUDE_PREFIX = '/';

/** One piece of server code, and where on the page it starts. */
interface ServerCode {
  text: string;
  /** Offset on the page of the code's first character. */
  offset: number;
  /** Characters the generated code puts before it (`Response.Write(`). */
  prefixLength: number;
}

interface PageInclude {
  path: string;
  offset: number;
  text: string;
}

const PAGE_PIECE =
  /<!--\s*#include\s+(file|virtual)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+))\s*-->|<script\b([^>]*)>([\s\S]*?)<\/script\s*>|<%([\s\S]*?)%>/gi;

const SERVER_ATTR = /\brunat\s*=\s*["']?\s*server\b/i;
const LANGUAGE_ATTR = /\blanguage\s*=\s*["']?\s*([a-z]+)/i;
const PAGE_LANGUAGE = /^\s*@[\s\S]*?\blanguage\s*=\s*["']?\s*([a-z]+)/i;

const isVbscript = (name: string): boolean => /^(?:vbscript|vbs)$/i.test(name);

/** Cut a page into its VBScript server code and its includes. */
export function readAspPage(source: string): { code: ServerCode[]; includes: PageInclude[] } {
  const code: ServerCode[] = [];
  const includes: PageInclude[] = [];
  let pageIsVbscript = true;
  const re = new RegExp(PAGE_PIECE.source, PAGE_PIECE.flags);
  let m: RegExpExecArray | null;
  while ((m = re.exec(source)) !== null) {
    if (m[1] !== undefined) {
      const raw = (m[2] ?? m[3] ?? m[4] ?? '').trim().replace(/\\/g, '/');
      if (!raw) continue;
      // `file` is relative to the including file; `virtual` to the web root.
      const path = m[1].toLowerCase() === 'virtual'
        ? ASP_VIRTUAL_INCLUDE_PREFIX + raw.replace(/^\/+/, '')
        : raw.replace(/^\/+/, '');
      includes.push({ path, offset: m.index, text: m[0] });
    } else if (m[6] !== undefined) {
      const attrs = m[5] ?? '';
      if (!SERVER_ATTR.test(attrs)) continue; // browser script
      const language = LANGUAGE_ATTR.exec(attrs)?.[1];
      if (language ? !isVbscript(language) : !pageIsVbscript) continue;
      code.push({ text: m[6], offset: m.index + m[0].indexOf('>') + 1, prefixLength: 0 });
    } else {
      const body = m[7] ?? '';
      const lead = /^\s*/.exec(body)![0].length;
      const at = m.index + 2 + lead; // first character after `<%` and its spaces
      if (body[lead] === '@') {
        const language = PAGE_LANGUAGE.exec(body)?.[1];
        if (language) pageIsVbscript = isVbscript(language);
        continue;
      }
      if (!pageIsVbscript) continue;
      if (body[lead] === '=') {
        const prefix = 'Response.Write(';
        code.push({ text: `${prefix}${body.slice(lead + 1)})`, offset: at + 1, prefixLength: prefix.length });
      } else {
        code.push({ text: body, offset: m.index + 2, prefixLength: 0 });
      }
    }
  }
  return { code, includes };
}

/** Line starts of a text, for offset → line lookups by binary search. */
function lineStarts(text: string): number[] {
  const starts = [0];
  for (let i = text.indexOf('\n'); i >= 0; i = text.indexOf('\n', i + 1)) starts.push(i + 1);
  return starts;
}

function lineOf(starts: number[], offset: number): number {
  let lo = 0;
  let hi = starts.length - 1;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (starts[mid]! <= offset) lo = mid;
    else hi = mid - 1;
  }
  return lo;
}

/**
 * The page's server code as one VBScript source, and for each of its lines the
 * page line it came from (0-based) and what to add to a column on it.
 */
export function buildAspSource(
  source: string,
  code: ServerCode[]
): { text: string; map: Array<{ line: number; shift: number }> } {
  const starts = lineStarts(source);
  const lines: string[] = [];
  const map: Array<{ line: number; shift: number }> = [];
  for (const piece of code) {
    const pageLine = lineOf(starts, piece.offset);
    const pageColumn = piece.offset - starts[pageLine]!;
    // Blank lines keep the code on its page line while the page is ahead.
    while (lines.length < pageLine) {
      map.push({ line: lines.length, shift: 0 });
      lines.push('');
    }
    const pieceLines = piece.text.split('\n');
    for (let i = 0; i < pieceLines.length; i++) {
      map.push({ line: pageLine + i, shift: i === 0 ? pageColumn - piece.prefixLength : 0 });
      lines.push(pieceLines[i]!.replace(/\r$/, ''));
    }
  }
  return { text: lines.join('\n') + '\n', map };
}

export class AspExtractor {
  constructor(
    private readonly filePath: string,
    private readonly source: string,
    private readonly extractCode: (text: string, language: Language) => ExtractionResult
  ) {}

  extract(): ExtractionResult {
    const startTime = Date.now();
    const { code, includes } = readAspPage(this.source);
    const { text, map } = buildAspSource(this.source, code);
    const result = code.length > 0 ? this.extractCode(text, 'vbscript') : null;

    const pageLines = lineStarts(this.source).length;
    const toPage = (line: number, column: number): { line: number; column: number } => {
      const at = map[line - 1];
      return at ? { line: at.line + 1, column: Math.max(0, column + at.shift) } : { line: Math.min(line, pageLines), column };
    };

    const nodes: Node[] = [];
    const edges: Edge[] = result?.edges ?? [];
    const unresolvedReferences: UnresolvedReference[] = [];
    let fileNode: Node | undefined;
    for (const node of result?.nodes ?? []) {
      if (node.kind === 'file') {
        fileNode = { ...node, language: 'asp', startLine: 1, startColumn: 0, endLine: pageLines, endColumn: 0 };
        nodes.push(fileNode);
        continue;
      }
      const start = toPage(node.startLine, node.startColumn);
      const end = toPage(node.endLine, node.endColumn);
      nodes.push({
        ...node,
        language: 'asp',
        startLine: start.line,
        startColumn: start.column,
        endLine: end.line,
        endColumn: end.column,
      });
    }
    if (!fileNode) {
      fileNode = this.fileNode(pageLines);
      nodes.unshift(fileNode);
    }
    for (const edge of edges) {
      if (edge.line !== undefined) {
        const at = toPage(edge.line, edge.column ?? 0);
        edge.line = at.line;
        if (edge.column !== undefined) edge.column = at.column;
      }
    }
    for (const ref of result?.unresolvedReferences ?? []) {
      const at = toPage(ref.line, ref.column);
      unresolvedReferences.push({ ...ref, line: at.line, column: at.column, filePath: this.filePath, language: 'asp' });
    }

    const starts = lineStarts(this.source);
    for (const include of includes) {
      const line = lineOf(starts, include.offset);
      const column = include.offset - starts[line]!;
      const importNode: Node = {
        id: generateNodeId(this.filePath, 'import', include.path, line + 1),
        kind: 'import',
        name: include.path,
        qualifiedName: `${this.filePath}::${include.path}`,
        filePath: this.filePath,
        language: 'asp',
        startLine: line + 1,
        endLine: line + 1,
        startColumn: column,
        endColumn: column + include.text.length,
        signature: include.text,
        updatedAt: Date.now(),
      };
      nodes.push(importNode);
      edges.push({ source: fileNode.id, target: importNode.id, kind: 'contains' });
      unresolvedReferences.push({
        fromNodeId: fileNode.id,
        referenceName: include.path,
        referenceKind: 'imports',
        line: line + 1,
        column,
        filePath: this.filePath,
        language: 'asp',
      });
    }

    return {
      nodes,
      edges,
      unresolvedReferences,
      errors: result?.errors ?? [],
      durationMs: Date.now() - startTime,
    };
  }

  /** The page's file node, when there is no server code to give one. */
  private fileNode(pageLines: number): Node {
    return {
      id: `file:${this.filePath}`,
      kind: 'file',
      name: this.filePath.split(/[/\\]/).pop() || this.filePath,
      qualifiedName: this.filePath,
      filePath: this.filePath,
      language: 'asp',
      startLine: 1,
      endLine: pageLines,
      startColumn: 0,
      endColumn: 0,
      isExported: false,
      updatedAt: Date.now(),
    };
  }
}
