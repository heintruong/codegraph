# Using the Classic ASP build of CodeGraph

This build of CodeGraph indexes Classic ASP and VBScript (`.asp`, `.asa`, `.inc`
holding server code, `.vbs`) on top of everything the release indexes. It replaces
the released `codegraph` on your machine: every project and every agent keeps
calling `codegraph` as before, so no config file needs a path.

Source: branch `feat/classic-asp` of https://github.com/heintruong/codegraph
(not yet merged upstream).

## Requirements

- Node.js 22.12 or newer, below 25 (`node --version`)
- git

## 1. Remove the released codegraph

Find what is installed: `where codegraph` (Windows) or `which -a codegraph` (macOS/Linux).

- Installed with npm: `npm uninstall -g @colbymchenry/codegraph`
- Installed with the Windows installer (`install.ps1`): close every agent session,
  delete or rename `%LOCALAPPDATA%\codegraph`, and remove
  `%LOCALAPPDATA%\codegraph\current\bin` from your user `Path`
  (Settings → System → About → Advanced system settings → Environment Variables).
- Installed with `install.sh` (macOS/Linux): delete the directory `which codegraph`
  points into and remove it from your shell's `PATH`.

## 2. Build and link this version

Clone it anywhere you like:

```bash
git clone -b feat/classic-asp https://github.com/heintruong/codegraph.git
cd codegraph
npm ci
npm run build
npm link
```

Open a new terminal and check:

```bash
codegraph --version
```

## 3. Connect your agent (first time only)

If you never ran it before:

```bash
codegraph install
```

If the release was already installed for your agent, nothing changes: its config
calls `codegraph` by name, which is now this build.

## 4. Index an ASP project

In the project's root:

```bash
codegraph init
```

Keep the index out of git, either in `.gitignore` or, without touching tracked
files, in `.git/info/exclude`:

```bash
echo ".codegraph/" >> .git/info/exclude
```

Check that the ASP code was read: `codegraph status` lists `asp` (and `vbscript`
for `.vbs` files) under "Files by Language".

A project indexed by the release may be reported as built by an older version;
rebuild it once with `codegraph index` when your agent asks.

## 5. Agent instructions (optional)

If your global agent instructions (for Claude Code, `~/.claude/CLAUDE.md`) say that
Classic ASP is not indexed, replace that with:

> The installed `codegraph` also indexes Classic ASP/VBScript (`.asp`, `.asa`, `.inc`
> holding server code, `.vbs`): in an indexed ASP project use CodeGraph for that code
> as for any other language. If the "Files by Language" list of `codegraph status` has
> no `asp` (or `vbscript`) line for a project that holds such files, its index
> predates that support: ask the user whether to rebuild it (`codegraph index`), and
> until then use Grep/Read for the ASP code.

## Updating

Close your agent sessions (on Windows a running server locks its files), then in
your clone:

```bash
git pull
npm ci
npm run build
```

Rebuild a project's index (`codegraph index`) when your agent reports it out of date.

## Going back to the release

```bash
npm unlink -g @colbymchenry/codegraph
npm install -g @colbymchenry/codegraph
```

Then rebuild each project's index once with `codegraph index`.

## What it does not do yet

- Calls through `Execute`, `ExecuteGlobal`, `Eval` or `GetRef` are not followed.
- A call on a variable is linked only when a `Set x = New SomeClass` for it is in
  the same procedure, the same file, a file it includes, or a page that includes it.
- JScript server code (`<%@ Language="JScript" %>`) is skipped.
