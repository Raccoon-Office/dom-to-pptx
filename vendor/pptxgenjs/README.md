# PptxGenJS source used by the exporter

This is the TypeScript source and public types from
[PptxGenJS v3.12.0](https://github.com/gitbrent/PptxGenJS/tree/v3.12.0),
commit `5a30b0f5c75a1b7495202155064e5b8595ecf8f8`.
The upstream MIT license is retained in `LICENSE`. Imported TypeScript is
formatted with the pinned Prettier version for consistent line endings;
syntax-tree comparison confirms the other source files and types are unchanged.

Only `src/gen-xml.ts` has local behavior changes. The rich-text paragraph
writer emits paragraph properties for the first run only; subsequent runs
keep their own text styles without adding conflicting paragraph properties.
Resolved Unicode font faces omit the vendor's constant legacy charset hints.

The root Rollup configuration compiles this source for both library outputs
and the standalone browser bundle. It does not patch `node_modules` or
rewrite emitted bundle strings to apply the fixes. The browser output is
formatted by Rollup with the repository's pinned Prettier version.

Rebuild with the repository's pinned toolchain:

```sh
pnpm install --frozen-lockfile
pnpm test
pnpm build
```

The retained npm `pptxgenjs` dependency provides the existing runtime
dependencies; the exporter implementation is resolved to this source tree.
When upgrading, compare this tree and its local paragraph change against the
new upstream source before replacing it.
