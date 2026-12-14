# tree-sitter-vbscript.wasm — provenance & rebuild

`src/extraction/wasm/tree-sitter-vbscript.wasm` is built from
[SasaCetkovic/tree-sitter-vbscript](https://github.com/SasaCetkovic/tree-sitter-vbscript)
(MIT) at commit `9581e3bc69d5f27ae0fb36384fbc25b109ab674b` with the patch in
`tree-sitter-vbscript.patch` applied. The patch carries `grammar.js` edits and
new `test/corpus` cases; `src/` is produced by `tree-sitter generate`.

It reads the server code of Classic ASP pages (`.asp`, `.asa`, and `.inc`
files that hold `<% … %>`), which the ASP extractor cuts out of the page, and
standalone `.vbs` files.

Alternatives considered: the vendored `vbnet` grammar parses 6–15% of ASP
server code clean as is and 38–87% with a rewrite layer (wrap in a `Module`,
blank `Set`, `Wend` → `End While`, parenthesise implicit calls, indent every
line because it misreads a column-0 statement starting with `R`); this
grammar parses 69–97% unpatched. `JJK96/tree-sitter-vbscript` and
`WhiteKr/tree-sitter-vbscript` carry no license and cannot be vendored.

## What the patch adds

Each item was found by a parse-error census of the server code of three public
Classic ASP applications (PieterCooreman/QuickerSite, jameswilson/asp-vbscript-cms,
davecan/Sane) and one private one:

1. A statement on the same line as a `Case` label, after a colon or after
   nothing (`Case 1: x = 2`, `Case 3   x = 2`, `Case Else y = 0`); `Case Foo(1)`
   stays one call expression.
2. The `Default` modifier on `Function` and `Sub`.
3. Spaces or tabs between a line continuation `_` and the line break.
4. Omitted arguments: `rs.GetString(, , a, b)`, `rs.Open sql, , 1, 3`, `f(a, )`.
5. Bracketed names: `Public Sub [Do]`, `Set [Select] = …`.
6. A procedure or a `For`/`For Each`/`Do`/`While`/`With` block whose body
   follows its header after a colon (`Sub Setup : End Sub`,
   `Property Get X : X = m : End Property`, `For i = 1 To n : s = s & x : Next`),
   on one line or going on over more.
7. A statement after `Else` on the `Else` line of a block `If`.
8. The `=<` and `=>` spellings VBScript accepts for `<=` and `>=`.
9. A call without parentheses whose first argument starts with `(`
   (`Assert (a Is b), msg`); `Foo (a)` alone stays a call expression. This is
   the grammar's one GLR conflict pair (`implicit_call_statement` against
   `_primary_expression` / `_expression`, decided by dynamic precedence).

Files parsing with no `ERROR`/`MISSING` node, unpatched → patched:
QuickerSite 97% → 100%, asp-vbscript-cms 97% → 99%, Sane 69% → 100%, the
private application 93% → 99%. What still fails sits next to errors in the
source itself (unbalanced parentheses, an `If` with no `Then`, garbled text).

## Rebuild

```bash
git clone https://github.com/SasaCetkovic/tree-sitter-vbscript
cd tree-sitter-vbscript
git checkout 9581e3bc69d5f27ae0fb36384fbc25b109ab674b
git apply /path/to/docs/grammars/tree-sitter-vbscript.patch
npm install tree-sitter-cli@0.25.10
npx tree-sitter generate
npx tree-sitter test                   # 169 corpus tests (needs a C compiler; they
                                       # were checked against the wasm instead)
npx tree-sitter build --wasm -o tree-sitter-vbscript.wasm   # needs emscripten or Docker
```

The CLI's Docker fallback uses emscripten 4.0.4; a local emsdk at the same
version works too, including on Windows (`emsdk install 4.0.4`,
`emsdk activate 4.0.4`, then `emsdk_env`; on Windows emsdk's own unzip fails
under a long path, so install it under a short one). Built that way from this
patch, the vendored wasm's sha256 is
`20b5e13236b1fdaa14c63f1b2fa2a3b09e9d95b6806efea27e7999612e03ba8c`.
A tree-sitter-cli 0.26 build (wasi-sdk) of the same sources parsed every file
of the four applications above to the same result.

## Upstreaming

Not yet sent. Each numbered item above is a self-contained change with its own
corpus tests, so they can be offered upstream one by one.
