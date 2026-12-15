/**
 * VBScript receivers: `x.Method` on an object the code builds.
 *
 * VBScript has no declared types, so a call on a variable told the name
 * matcher only the method's name, and the common ones (`Pick`, `Save`,
 * `Execute`) are defined by many classes. What a variable holds is written
 * where it is assigned: `Set x = New cls_page` names a class of the project,
 * `Set rs = Server.CreateObject("ADODB.Recordset")` an object from outside
 * it, which has none of the project's methods.
 *
 * A page shares its globals with every file included into it, so the
 * assignment is looked for outward: in the procedure that makes the call, in
 * its file, in the files that file includes, then in the pages that include
 * it (`begin.asp` builds `selectedPage`, `process.asp` calls it, and a third
 * page includes both). The nearest place that assigns the variable decides.
 */
import type { Node } from '../types';
import { resolveAspInclude } from './import-resolver';
import type { ResolutionContext, ResolvedRef, UnresolvedRef } from './types';

/** What a variable is set to: a class the code names (lowercased), or null for an object from outside the project. */
interface Binding { line: number; cls: string | null }

const NEW_RE = /\bSet\s+([A-Za-z_]\w*)\s*=\s*New\s+([A-Za-z_]\w*)/gi;
const OUTSIDE_RE = /\bSet\s+([A-Za-z_]\w*)\s*=\s*(?:Server\s*\.\s*)?(?:CreateObject|GetObject)\b/gi;

const ASP_INTRINSICS = new Set(['request', 'response', 'server', 'session', 'application', 'err', 'objectcontext', 'wscript']);

const BINDINGS = new WeakMap<ResolutionContext, Map<string, Map<string, Binding[]>>>();
const VISIBLE = new WeakMap<ResolutionContext, Map<string, Array<Set<string>>>>();
const INCLUDES = new WeakMap<ResolutionContext, { down: Map<string, string[]>; up: Map<string, string[]> }>();

export function isVbscriptLanguage(language: string): boolean {
  return language === 'vbscript' || language === 'asp';
}

/** Each variable a file `Set`s, lowercased, with where and to what. Read once per file. */
function bindingsIn(file: string, context: ResolutionContext): Map<string, Binding[]> {
  let byFile = BINDINGS.get(context);
  if (!byFile) BINDINGS.set(context, (byFile = new Map()));
  let found = byFile.get(file);
  if (found) return found;
  found = new Map();
  const lines = context.getFileLines?.(file) ?? context.readFile(file)?.split(/\r?\n/) ?? [];
  const add = (name: string, binding: Binding): void => {
    const key = name.toLowerCase();
    const list = found!.get(key);
    if (list) list.push(binding); else found!.set(key, [binding]);
  };
  lines.forEach((text, i) => {
    if (!/\bset\b/i.test(text)) return;
    const code = text.replace(/^\s*'.*$/, '');
    for (const m of code.matchAll(NEW_RE)) add(m[1]!, { line: i + 1, cls: m[2]!.toLowerCase() });
    for (const m of code.matchAll(OUTSIDE_RE)) add(m[1]!, { line: i + 1, cls: null });
  });
  byFile.set(file, found);
  return found;
}

/** The include graph between the project's ASP files, both ways. Built once from the include nodes. */
function includeGraph(context: ResolutionContext): { down: Map<string, string[]>; up: Map<string, string[]> } {
  let graph = INCLUDES.get(context);
  if (graph) return graph;
  graph = { down: new Map(), up: new Map() };
  const push = (map: Map<string, string[]>, key: string, value: string): void => {
    const list = map.get(key);
    if (list) list.push(value); else map.set(key, [value]);
  };
  for (const include of context.getNodesByKind('import')) {
    if (include.language !== 'asp') continue;
    const target = resolveAspInclude(include.name, include.filePath, context);
    if (!target || target.filePath === include.filePath) continue;
    push(graph.down, include.filePath, target.filePath);
    push(graph.up, target.filePath, include.filePath);
  }
  INCLUDES.set(context, graph);
  return graph;
}

/** Every file reachable from `starts` through `edges`, the starts included. */
function reach(starts: string[], edges: Map<string, string[]>): Set<string> {
  const seen = new Set(starts);
  const queue = [...starts];
  while (queue.length > 0) {
    for (const next of edges.get(queue.pop()!) ?? []) {
      if (!seen.has(next)) { seen.add(next); queue.push(next); }
    }
  }
  return seen;
}

/** The files whose globals a file sees, nearest first: itself, what it includes, then the pages that include it and what those include. */
function visibleFiles(file: string, context: ResolutionContext): Array<Set<string>> {
  let byFile = VISIBLE.get(context);
  if (!byFile) VISIBLE.set(context, (byFile = new Map()));
  const known = byFile.get(file);
  if (known) return known;
  const { down, up } = includeGraph(context);
  const included = reach([file], down);
  const pages = [...reach([file], up)];
  const shared = reach(pages, down);
  const rings = [new Set([...included].filter((f) => f !== file)), new Set([...shared].filter((f) => !included.has(f)))];
  byFile.set(file, rings);
  return rings;
}

/** The class a variable holds where a call is made, as the nearest assignment of it says; undefined when nothing assigns it. */
function receiverClasses(receiver: string, ref: UnresolvedRef, context: ResolutionContext): Array<string | null> | undefined {
  const key = receiver.toLowerCase();
  const own = bindingsIn(ref.filePath, context).get(key);
  if (own) {
    const caller = context.getNodeById?.(ref.fromNodeId);
    const local = caller && caller.kind !== 'file'
      ? own.filter((b) => b.line >= caller.startLine && b.line <= caller.endLine)
      : [];
    return [...new Set((local.length > 0 ? local : own).map((b) => b.cls))];
  }
  for (const ring of visibleFiles(ref.filePath, context)) {
    const classes = new Set<string | null>();
    for (const file of ring) for (const b of bindingsIn(file, context).get(key) ?? []) classes.add(b.cls);
    if (classes.size > 0) return [...classes];
  }
  return undefined;
}

/** The project's VBScript classes of a name (copies of one class may sit in several files). */
function projectClasses(cls: string, context: ResolutionContext): Node[] {
  return context.getNodesByLowerName(cls).filter((n) => n.kind === 'class' && isVbscriptLanguage(n.language));
}

/**
 * Resolve `receiver.method` through what the receiver was `Set` to: that
 * class's method, else nothing of the project's (an object from outside it,
 * or a class without the method). Undefined when no assignment of the
 * receiver is in sight, for the name strategies.
 */
export function matchVbscriptTypedCall(
  receiver: string,
  method: string,
  ref: UnresolvedRef,
  context: ResolutionContext,
): ResolvedRef | null | undefined {
  if (!/^[A-Za-z_]\w*$/.test(receiver)) return undefined;
  // `Request.Form`, `Server.MapPath`: ASP's own objects, no class of the project.
  if (ASP_INTRINSICS.has(receiver.toLowerCase())) return null;
  const classes = receiverClasses(receiver, ref, context);
  if (!classes) return undefined;
  const wanted = method.toLowerCase();
  const targets: Node[] = [];
  for (const cls of classes) {
    if (cls === null) continue;
    const owners = projectClasses(cls, context);
    if (owners.length === 0) continue; // `New RegExp`: a class VBScript itself provides
    const members = context.getNodesByLowerName(wanted).filter((n) =>
      (n.kind === 'method' || n.kind === 'property') && isVbscriptLanguage(n.language) &&
      owners.some((o) => o.filePath === n.filePath && n.startLine >= o.startLine && n.endLine <= o.endLine));
    // Copies of one class in several files: the one this file can see.
    if (members.length > 1) {
      const [near, far] = visibleFiles(ref.filePath, context);
      const seen = members.filter((n) => n.filePath === ref.filePath || near!.has(n.filePath) || far!.has(n.filePath));
      targets.push(...(seen.length > 0 ? seen : members).slice(0, 1));
    } else {
      targets.push(...members);
    }
  }
  if (targets.length === 1) return { original: ref, targetNodeId: targets[0]!.id, confidence: 0.9, resolvedBy: 'instance-method' };
  // Two classes assigned to the variable that both have the method: no guess between them.
  return targets.length > 1 ? undefined : null;
}

const MEMBER_KINDS = new Set(['method', 'property', 'field']);

/**
 * A bare name (`Trim(s)`, `Len(s)`) is a procedure, constant or variable of
 * the pages, VBScript's own function, or a member of the class the call is
 * written in: never another class's member, which only `obj.Name` reaches.
 * Without this every bare `Len` linked to a string helper class's `Len`.
 * Of several copies of a procedure (pages copy their helpers), the one the
 * calling page includes is called. Undefined when the project defines no such
 * name, for the general strategies.
 */
export function matchVbscriptBareName(ref: UnresolvedRef, context: ResolutionContext): ResolvedRef | null | undefined {
  const name = ref.referenceName.toLowerCase();
  const candidates = context.getNodesByLowerName(name).filter((n) => isVbscriptLanguage(n.language));
  if (candidates.length === 0) return undefined;
  const own = ownMember(name, candidates, ref, context);
  if (own) return { original: ref, targetNodeId: own.id, confidence: 0.9, resolvedBy: 'instance-method' };
  // A call names a procedure and `New X` a class: `RS("name")` on a recordset
  // another file declares reads a field and calls nothing.
  const wanted = ref.referenceKind === 'instantiates' ? 'class' : ref.referenceKind === 'calls' ? 'function' : undefined;
  const globals = candidates.filter((n) => (wanted ? n.kind === wanted : !MEMBER_KINDS.has(n.kind)));
  if (globals.length === 0) return null;
  // The page's own copy, else one from an included or including file, else any.
  const visible = [new Set([ref.filePath]), ...visibleFiles(ref.filePath, context)];
  const ring = visible.map((files) => globals.filter((n) => files.has(n.filePath))).find((r) => r.length > 0) ?? globals;
  // Several copies: the one nearest the caller in the tree (a moved page's broken include meant its own folder's copy).
  const shared = (p: string) => { let i = 0; while (i < p.length && p[i] === ref.filePath[i]) i++; return p.lastIndexOf('/', i - 1) + 1; };
  const depth = (p: string) => p.split('/').length;
  const chosen = [...ring].sort((a, b) => shared(b.filePath) - shared(a.filePath) || depth(a.filePath) - depth(b.filePath) ||
    a.filePath.localeCompare(b.filePath) || a.startLine - b.startLine)[0]!;
  return { original: ref, targetNodeId: chosen.id, confidence: ring.length === 1 ? 0.9 : 0.7, resolvedBy: 'exact-match' };
}

/** The member of the class enclosing the call that has this (lowercased) name, from its own file. */
function ownMember(name: string, candidates: Node[], ref: UnresolvedRef, context: ResolutionContext): Node | undefined {
  const caller = context.getNodeById?.(ref.fromNodeId);
  const sep = caller?.qualifiedName.indexOf('::') ?? -1;
  if (!caller || sep < 0) return undefined;
  const qualified = `${caller.qualifiedName.slice(0, sep)}::${name}`.toLowerCase();
  // `tpl "top", 0` on a field calls its object's default member, not a procedure of the class.
  const kinds = ref.referenceKind === 'calls' ? ['method', 'property'] : [...MEMBER_KINDS];
  return candidates.find((n) => kinds.includes(n.kind) && n.filePath === ref.filePath && n.qualifiedName.toLowerCase() === qualified);
}

/** Drop what was read, so a sync never resolves against a changed file's old assignments or includes. */
export function clearVbscriptReceiverMemos(context: ResolutionContext): void {
  BINDINGS.delete(context);
  VISIBLE.delete(context);
  INCLUDES.delete(context);
}
