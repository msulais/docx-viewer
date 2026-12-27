# AGENTS.md

## Code Style

- Use TypeScript with `erasableSyntaxOnly` and `verbatimModuleSyntax` (`import type` for types; `as const` objects instead of `enum`).
- Indent with **tabs**, never spaces.
- **No semicolons** unless syntactically required.
- **Always use curly brackets `{ ... }`** for blocks (`if`, `else`, `for`, `while`, `try`, `catch`, `finally`), with `else`, `else if`, `catch`, and `finally` on a new line. Arrow functions are an exception (e.g. `.forEach(v => isTrue && arr.push(v))`).
- Keep code lines under 100 characters (long strings are an exception).

## Testing & Documentation

- Use `bun` instead of `npm` (and `bunx` instead of `npx`) for running scripts and CLI commands.
- Test and document every change (via markdown docs or code comments).
- Always update the demo (`src/demo/`) whenever a new component is added or an existing component changes. The demo must stay up to date.
- Skip self-explanatory comments. Comment only exported symbols, public methods, or non-obvious internal logic.
- When updating the package version, keep `package.json` and `jsr.json` at the same version.
- Keep `AGENTS.md` explanations simple and concise — avoid unnecessary words.