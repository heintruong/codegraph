import type { Node as SyntaxNode } from 'web-tree-sitter';
import { getNodeText } from '../tree-sitter-helpers';
import type { LanguageExtractor } from '../tree-sitter-types';

/**
 * VBScript — standalone `.vbs` files, and the server code of Classic ASP pages,
 * which the AspExtractor cuts out of the page and hands here as language
 * `vbscript` (grammar: SasaCetkovic/tree-sitter-vbscript with
 * docs/grammars/tree-sitter-vbscript.patch).
 *
 * A call needs no parentheses (`Foo a, b`, `Call Foo(a)`, a bare `Foo` or
 * `obj.Method` statement), so calls are read here, in `extractBareCall` for a
 * procedure's body and in `visitNode` for page-level code, rather than from
 * `callTypes`.
 */

/**
 * The ASP and Windows Script Host objects every page reaches without declaring
 * them. A call through one (`Response.Write`, `Server.CreateObject`) never names
 * a project symbol, and its member name alone (`Write`, `Execute`) would be
 * matched to some same-named method of the project's own.
 */
const INTRINSIC_OBJECTS = /^(?:response|request|server|session|application|err|objectcontext|asperror|wscript)$/i;

/** `[Do]` → `Do`: a bracketed name is the name inside the brackets. */
function unbracket(name: string): string {
  return name.length > 2 && name.startsWith('[') && name.endsWith(']') ? name.slice(1, -1) : name;
}

/**
 * The grammar binds a call looser than an operator: `a & Foo(x)` parses as
 * `(a & Foo)(x)` and `1 + obj.M(x)` as `(1 + obj).M(x)`. What is called, or
 * called through, is the right-most operand.
 */
function rightmost(node: SyntaxNode | null): SyntaxNode | null {
  while (node?.type === 'binary_expression') node = node.childForFieldName('right');
  return node;
}

/** `a` or `a.b.c` as written, for a receiver that is a chain of plain names; undefined otherwise. */
function receiverPath(node: SyntaxNode | null, source: string): string | undefined {
  node = rightmost(node);
  if (node?.type === 'identifier') return unbracket(getNodeText(node, source));
  if (node?.type !== 'member_expression') return undefined;
  const object = receiverPath(node.childForFieldName('object'), source);
  const property = node.childForFieldName('property');
  return object && property ? `${object}.${unbracket(getNodeText(property, source))}` : undefined;
}

/**
 * The name a callee expression calls: `Foo`, `obj.Foo`, `a.b.Foo`, or `Foo`
 * for a call through `Me` or through anything that is not a chain of names. A
 * call through an intrinsic object has no name to give.
 */
function calleeName(fn: SyntaxNode | null, source: string): string | undefined {
  fn = rightmost(fn);
  if (!fn) return undefined;
  // `Request("id")` / `Session("user")` read a collection.
  if (fn.type === 'identifier') {
    const name = getNodeText(fn, source);
    return INTRINSIC_OBJECTS.test(name) ? undefined : unbracket(name);
  }
  if (fn.type !== 'member_expression' && fn.type !== 'unqualified_member_expression') return undefined;
  const property = fn.childForFieldName('property');
  if (!property) return undefined;
  const member = unbracket(getNodeText(property, source));
  // `.Save` inside `With x … End With` is a call on the innermost With's object.
  let object = fn.childForFieldName('object');
  if (fn.type === 'unqualified_member_expression') {
    let block = fn.parent;
    while (block && block.type !== 'with_statement') block = block.parent;
    object = block?.childForFieldName('object') ?? null;
  }
  const receiver = receiverPath(object, source);
  if (!receiver) return member;
  const [first, ...rest] = receiver.split('.');
  if (INTRINSIC_OBJECTS.test(first!)) return undefined;
  if (/^me$/i.test(first!)) return rest.length > 0 ? `${rest.join('.')}.${member}` : member;
  return `${receiver}.${member}`;
}

const SCOPE_TYPES = new Set([
  'function_declaration', 'sub_declaration',
  'property_get_statement', 'property_let_statement', 'property_set_statement',
]);

/**
 * Names declared in each scope of a tree, lowercased: a procedure's parameters
 * and `Dim`s, a class's fields, and the page's own (keyed -1). Built once per
 * scope, on first use.
 */
const declaredNames = new WeakMap<object, Map<number, Set<string>>>();

function namesDeclaredIn(scope: SyntaxNode, source: string): Set<string> {
  const byScope = declaredNames.get(scope.tree) ?? new Map<number, Set<string>>();
  declaredNames.set(scope.tree, byScope);
  const key = scope.type === 'source_file' ? -1 : scope.startIndex;
  let names = byScope.get(key);
  if (names) return names;
  names = new Set<string>();
  const stack: SyntaxNode[] = [...scope.namedChildren];
  while (stack.length > 0) {
    const n = stack.pop()!;
    // A nested procedure or class is a scope of its own.
    if (SCOPE_TYPES.has(n.type) || n.type === 'class_statement') continue;
    if (n.type === 'declared_variable' || n.type === 'constant_definition' || n.type === 'parameter') {
      const name = n.childForFieldName('name');
      if (name) names.add(unbracket(getNodeText(name, source)).toLowerCase());
      continue;
    }
    stack.push(...n.namedChildren);
  }
  byScope.set(key, names);
  return names;
}

/**
 * Whether `name(…)` at `node` reads a variable — an array element, a
 * recordset field, a dictionary item — rather than calling a procedure: the
 * name is declared in the enclosing procedure, its class, or the page.
 */
function isDeclaredVariable(node: SyntaxNode, name: string, source: string): boolean {
  const want = name.toLowerCase();
  for (let p = node.parent; p; p = p.parent) {
    if (SCOPE_TYPES.has(p.type) || p.type === 'class_statement') {
      if (namesDeclaredIn(p, source).has(want)) return true;
    } else if (p.type === 'source_file') {
      return namesDeclaredIn(p, source).has(want);
    }
  }
  return false;
}

/** The procedure or method a statement or expression calls, if it is a call. */
function callOf(node: SyntaxNode, source: string): string | undefined {
  switch (node.type) {
    case 'call_expression': {
      // `arr(i) = x` / `Set d(k) = o` write an element.
      const parent = node.parent;
      const left = parent?.type === 'assignment_expression' || parent?.type === 'set_statement'
        ? parent.childForFieldName('left') : null;
      if (left && left.startIndex === node.startIndex && left.endIndex === node.endIndex) return undefined;
      const fn = rightmost(node.childForFieldName('function'));
      if (fn?.type === 'identifier' && isDeclaredVariable(node, getNodeText(fn, source), source)) return undefined;
      return calleeName(fn, source);
    }
    case 'implicit_call_statement':
      return calleeName(node.childForFieldName('function'), source);
    // `Call Foo` / `Call obj.Foo` with no argument list; `Call Foo(a)` holds a
    // call_expression, which is read on its own.
    case 'call_statement': {
      const target = node.namedChild(0);
      return target?.type === 'call_expression' ? undefined : calleeName(target, source);
    }
    // A statement that is only a name calls it: `DoWork`, `rs.MoveNext`.
    case 'expression_statement': {
      const only = node.namedChildCount === 1 ? node.namedChild(0) : null;
      return only && /^(?:identifier|member_expression|unqualified_member_expression)$/.test(only.type) ? calleeName(only, source) : undefined;
    }
    default:
      return undefined;
  }
}

/** `Public` / `Private` on a declaration; VBScript members are public by default. */
function accessOf(node: SyntaxNode): 'public' | 'private' {
  const modifier = node.childForFieldName('access_modifier');
  return modifier && /^private$/i.test(modifier.text) ? 'private' : 'public';
}

/** A declaration's header: its first line, up to a `:` that starts its body. */
function headerOf(node: SyntaxNode, source: string): string {
  const firstLine = getNodeText(node, source).split(/\r?\n/, 1)[0] ?? '';
  const colon = firstLine.indexOf(':');
  return (colon >= 0 ? firstLine.slice(0, colon) : firstLine).trim();
}

const PROCEDURE_TYPES = new Set(['function_declaration', 'sub_declaration']);

export const vbscriptExtractor: LanguageExtractor = {
  // A procedure outside a class is a function, minted in visitNode: the
  // declaration is its own body, and the body walker would read a
  // `functionTypes` root as a nested function of itself, forever.
  functionTypes: [],
  classTypes: ['class_statement'],
  methodTypes: [
    'function_declaration',
    'sub_declaration',
    // `Property Get/Let/Set` — accessors with bodies, indexed as methods.
    'property_get_statement',
    'property_let_statement',
    'property_set_statement',
  ],
  interfaceTypes: [],
  structTypes: [],
  enumTypes: [],
  typeAliasTypes: [],
  importTypes: [],
  callTypes: [],
  // Dim / Const / Public / Private are read in visitNode below.
  variableTypes: [],
  nameField: 'name',
  bodyField: 'body',
  paramsField: 'parameters',
  // A declaration's statements are its own children (the grammar has no body
  // node), so the declaration is its own body.
  resolveBody: (node: SyntaxNode) => node,
  resolveName: (node, source) => {
    const name = node.childForFieldName('name');
    return name ? unbracket(getNodeText(name, source)) : undefined;
  },
  getSignature: headerOf,
  getVisibility: accessOf,
  extractBareCall: (node, source) => callOf(node, source),
  visitNode: (node, ctx) => {
    // A Sub or Function outside a class (in a class, the method path takes it).
    if (PROCEDURE_TYPES.has(node.type) && node.parent?.type !== 'class_statement_group') {
      const nameNode = node.childForFieldName('name');
      if (!nameNode) return false;
      const fn = ctx.createNode('function', unbracket(getNodeText(nameNode, ctx.source)), node, {
        signature: headerOf(node, ctx.source),
        visibility: accessOf(node),
      });
      if (fn) {
        ctx.pushScope(fn.id);
        ctx.visitFunctionBody(node, fn.id);
        ctx.popScope();
      }
      return true;
    }

    // Page-level code: the body walker (extractBareCall) does not reach it.
    const called = callOf(node, ctx.source);
    if (called) {
      const fromNodeId = ctx.nodeStack[ctx.nodeStack.length - 1];
      if (fromNodeId) {
        ctx.addUnresolvedReference({
          fromNodeId,
          referenceName: called,
          referenceKind: 'calls',
          line: node.startPosition.row + 1,
          column: node.startPosition.column,
        });
      }
      return false; // its arguments may call too
    }

    // `Dim a, b` / `Public x` / `Const MAX = 10` at page level are the page's
    // variables and constants (VBScript has no block scope); in a class body
    // they are its fields. Locals in a procedure are never visited here.
    if (node.type === 'variable_declaration' || node.type === 'constant_declaration') {
      const inClass = node.parent?.parent?.type === 'class_statement_group';
      const keyword = node.childForFieldName('keyword');
      if (keyword && /^redim/i.test(keyword.text)) return true; // re-dimensions an array declared elsewhere
      const isConst = node.type === 'constant_declaration';
      const kind = isConst ? 'constant' : inClass ? 'field' : 'variable';
      for (const item of node.namedChildren) {
        if (item?.type !== 'declared_variable' && item?.type !== 'constant_definition') continue;
        const name = item.childForFieldName('name');
        if (!name) continue;
        ctx.createNode(kind, unbracket(getNodeText(name, ctx.source)), item, {
          signature: getNodeText(item, ctx.source).trim(),
          visibility: accessOf(node),
        });
      }
      return true;
    }
    return false;
  },
};
