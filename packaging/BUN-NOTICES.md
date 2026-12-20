# Bun and LGPL notices for the standalone `astra` program

The standalone `astra` program is compiled with [Bun](https://github.com/oven-sh/bun/tree/bun-v1.5.0) **`bun-v1.5.0`** (MIT licence; see [`LICENSE.md`](https://github.com/oven-sh/bun/blob/bun-v1.5.0/LICENSE.md)), and therefore contains the Bun runtime. These notices do not apply to the npm packages, which run on Node.js.

## Bun's licence

Bun's `LICENSE.md` at that tag says: "Bun itself is MIT-licensed." Its repository publishes no separate copyright line; Bun is developed by Oven and its contributors. The MIT licence reads:

> Permission is hereby granted, free of charge, to any person obtaining a copy of this software and associated documentation files (the "Software"), to deal in the Software without restriction, including without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the Software, and to permit persons to whom the Software is furnished to do so, subject to the following conditions:
>
> The above copyright notice and this permission notice shall be included in all copies or substantial portions of the Software.
>
> THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.

## LGPL libraries included in `astra`

Bun statically links these GNU LGPL-licensed libraries into the `astra` executable:

- **JavaScriptCore and WebCore** (from WebKit) — **GNU Library General Public License v2.0 (LGPL-2.0)**
  - Full text: [`LGPL-2.0.txt`](LGPL-2.0.txt) (copied from `https://ftp.gnu.org/gnu/Licenses/lgpl-2.0.txt`)
  - Exact source revision built by `bun-v1.5.0`: [`oven-sh/WebKit`](https://github.com/oven-sh/WebKit/tree/98ba5155977261a0fdb17431816ab17b7fff031b) commit `98ba5155977261a0fdb17431816ab17b7fff031b` (release tag `autobuild-98ba5155977261a0fdb17431816ab17b7fff031b`, pinned in `WEBKIT_VERSION` in [`scripts/build/deps/webkit.ts`](https://github.com/oven-sh/bun/blob/bun-v1.5.0/scripts/build/deps/webkit.ts))
- **tinycc** — **GNU Lesser General Public License v2.1 (LGPL-2.1)**
  - Full text: [`LGPL-2.1.txt`](LGPL-2.1.txt) (copied from `https://ftp.gnu.org/gnu/Licenses/lgpl-2.1.txt`)
  - Exact source revision built by `bun-v1.5.0`: [`oven-sh/tinycc`](https://github.com/oven-sh/tinycc/tree/05f0fafaa3be31e31d7b4b5c17dc60f62c991171) commit `05f0fafaa3be31e31d7b4b5c17dc60f62c991171` (SHA-256 `4834114e5ee1c4f3cc39f29399698747a6177aa1b69b1e00d031a0b33671e115`, pinned in `TINYCC_COMMIT` in [`scripts/build/deps/tinycc.ts`](https://github.com/oven-sh/bun/blob/bun-v1.5.0/scripts/build/deps/tinycc.ts)), with Bun's patches `patches/tinycc/tcc.h.patch`, `patches/tinycc/check-getcwd.patch`, and `patches/tinycc/xcselect-path.patch`

Nothing in ASTra's licence restricts modifying these programs for your own use or reverse engineering them to debug those changes.

## Written offer for source code and relink materials

For **three years** from the date you receive a copy of the standalone `astra` program, Attentionform will provide upon request, for a charge no more than the cost of physically performing the distribution, the complete corresponding machine-readable source code of the LGPL libraries listed above (JavaScriptCore/WebCore and tinycc, including any patches) and the materials needed to rebuild and relink `astra` against a modified version of them.

To request these materials, contact:

- Email: `astra@attentionform.com` (backup address: `attentionform@protonmail.com`)
- Or open a request at: <https://github.com/Attentionform/astra/issues>

Include the version printed by `astra --version` and your operating system and processor architecture.

## How to rebuild and relink from public source

ASTra's source code is public at <https://github.com/Attentionform/astra>.

1. **Rebuild Bun with a modified JavaScriptCore/WebKit** (steps from Bun's `LICENSE.md` at tag `bun-v1.5.0`):

   ```sh
   git clone --branch bun-v1.5.0 https://github.com/oven-sh/bun.git
   cd bun
   git clone https://github.com/oven-sh/WebKit vendor/WebKit
   bun sync-webkit-source   # checks out WEBKIT_VERSION from scripts/build/deps/webkit.ts
   # apply your changes under vendor/WebKit
   bun run build:local
   ```

   This compiles JavaScriptCore, compiles Bun's `.cpp` bindings for JavaScriptCore (the object files that use JavaScriptCore), and produces a rebuilt `bun` binary. To modify `tinycc`, apply your changes to `oven-sh/tinycc` commit `05f0fafaa3be31e31d7b4b5c17dc60f62c991171` (with the three patches listed above) and rebuild Bun.

2. **Rebuild `astra` against your `bun` binary** (replace `<tag>` with the release tag of your copy, from `astra --version`):

   ```sh
   git clone --branch <tag> https://github.com/Attentionform/astra.git
   cd astra
   npm ci
   npm run build:packages
   # put your rebuilt `bun` first on PATH, then:
   node scripts/build-standalone.mjs --out dist-standalone/astra
   ```

   Place `ooxml-validator` (`ooxml-validator.exe` on Windows) from the same release beside the rebuilt `astra` executable. For another target, pass `--target <bun target>` (for example `bun-linux-arm64` or `bun-windows-x64`).

## Other libraries listed in Bun `bun-v1.5.0` `LICENSE.md`

The tables below reproduce every entry from Bun's [`LICENSE.md`](https://github.com/oven-sh/bun/blob/bun-v1.5.0/LICENSE.md) at tag `bun-v1.5.0`.

### Linked libraries

| Library | Licence |
|---|---|
| [`boringssl`](https://boringssl.googlesource.com/boringssl/) | [several licenses](https://boringssl.googlesource.com/boringssl/+/refs/heads/master/LICENSE) |
| [`brotli`](https://github.com/google/brotli) (not linked: the Brotli codec is derived from parts of it) | MIT |
| [`libarchive`](https://github.com/libarchive/libarchive) (not linked: `src/tar` is derived from parts of it) | [several licenses](https://github.com/libarchive/libarchive/blob/master/COPYING) |
| [`llhttp`](https://github.com/nodejs/llhttp) (not linked: `src/http1` is derived from parts of it) | MIT |
| [`lol-html`](https://github.com/cloudflare/lol-html/tree/master/c-api) | BSD 3-Clause |
| [`ls-hpack`](https://github.com/litespeedtech/ls-hpack) (not linked: `src/hpack` is derived from parts of it) | MIT |
| [`ls-qpack`](https://github.com/litespeedtech/ls-qpack) | MIT |
| [`lsquic`](https://github.com/litespeedtech/lsquic) | MIT (portions derived from [Chromium proto-quic](https://github.com/litespeedtech/lsquic/blob/master/LICENSE.chrome), BSD 3-Clause) |
| [`mimalloc`](https://github.com/microsoft/mimalloc) (not linked: `src/malloc` has its interface, and is derived from parts of it) | MIT |
| [`picohttpparser`](https://github.com/h2o/picohttpparser) (not linked: `src/http1` is derived from parts of it) | dual-licensed under the Perl License or the MIT License |
| [`rcedit`](https://github.com/electron/rcedit) (not linked: some Windows code in `src/sys` is derived from it) | MIT |
| [`zstd`](https://github.com/facebook/zstd) (not linked: `src/zstd` is derived from parts of it) | dual-licensed under the BSD License or GPLv2 license |
| [`simdutf`](https://github.com/simdutf/simdutf) | Apache 2.0 |
| [`tinycc`](https://github.com/tinycc/tinycc) | LGPL v2.1 |
| [`uSockets`](https://github.com/uNetworking/uSockets) | Apache 2.0 |
| [`zlib-ng`](https://github.com/zlib-ng/zlib-ng) (not linked: `src/zlib` is derived from parts of it) | zlib |
| [`c-ares`](https://github.com/c-ares/c-ares) (not linked: `src/dns` is derived from parts of it) | MIT |
| [`libicu`](https://github.com/unicode-org/icu) 79 (its data are linked, and `src/icu` is derived from parts of its code) | [license here](https://github.com/unicode-org/icu/blob/main/icu4c/LICENSE) |
| [`libbase64`](https://github.com/aklomp/base64/blob/master/LICENSE) | BSD 2-Clause |
| [`libuv`](https://github.com/libuv/libuv) (not linked: `src/jsc/bindings/libuv` has its headers, and some Windows code is derived from it) | MIT |
| [`libdeflate`](https://github.com/ebiggers/libdeflate) (not linked: `src/deflate`, `src/zlib/one_shot` and the checksum kernels are derived from it) | [MIT](https://github.com/ebiggers/libdeflate/blob/master/COPYING) |
| [`libjpeg-turbo`](https://github.com/libjpeg-turbo/libjpeg-turbo) (not linked: the JPEG codec is derived from parts of it, and so based in part on the work of the Independent JPEG Group) | [BSD 3-Clause / IJG / zlib](https://github.com/libjpeg-turbo/libjpeg-turbo/blob/main/LICENSE.md) |
| [`libspng`](https://github.com/randy408/libspng) (not linked: `src/png` is derived from parts of it) | BSD 2-Clause |
| [`stb_image`](https://github.com/nothings/stb) (not linked: the PNG codec finds the Paeth predictor its way) | MIT or public domain |
| [`libwebp`](https://github.com/webmproject/libwebp) (not linked: `src/webp` is derived from parts of it) | BSD 3-Clause |
| [`highway`](https://github.com/google/highway) | Apache 2.0 |
| [`uucode`](https://github.com/jacobsandlund/uucode) | MIT |
| A fork of [`uWebsockets`](https://github.com/jarred-sumner/uwebsockets) (`src/http1` and `src/websocket` are derived from parts of it) | Apache 2.0 |
| Parts of [Tigerbeetle's IO code](https://github.com/tigerbeetle/tigerbeetle/blob/532c8b70b9142c17e07737ab6d3da68d7500cbca/src/io/windows.zig#L1) | Apache 2.0 |
| `__cxa_thread_atexit` fallback from [LLVM libc++abi](https://github.com/llvm/llvm-project/blob/llvmorg-19.1.0/libcxxabi/src/cxa_thread_atexit.cpp) | Apache 2.0 with LLVM exception |
| Ports of [`typescript-go`](https://github.com/microsoft/typescript-go) (type checker behind `bun check` and parser shared with `bun lint` and `bun fmt`; uses TypeScript's diagnostic messages and `lib.*.d.ts` files) | Apache 2.0 |
| Ports of [ESLint](https://github.com/eslint/eslint) in `bun lint` (code path analysis, helpers such as `ast-utils.js`, config and comment handling, rules, `eslint:recommended` and `eslint:all` presets, parts of `src/lint/js_plugin/worker/main.js`, `LintReport.cpp`, `LintSourceCode.cpp`, `LintTokens.cpp`) | MIT |
| Ports of [`typescript-eslint`](https://github.com/typescript-eslint/typescript-eslint) in `bun lint` (rules, `type-utils`, `util` helpers, presets, `typescript-estree` error messages, `scope-manager` `lib` globals) | MIT |
| Port of [`esquery`](https://github.com/estools/esquery) in `bun lint` | BSD 3-Clause |
| Ports of [`@eslint-community/regexpp`](https://github.com/eslint-community/regexpp), [`@eslint-community/eslint-utils`](https://github.com/eslint-community/eslint-utils), [`levn`](https://github.com/gkz/levn), [`natural-compare`](https://github.com/litejs/natural-compare-lite), and parts of [`ts-api-utils`](https://github.com/JoshuaKGoldberg/ts-api-utils) and [`@eslint/eslintrc`](https://github.com/eslint/eslintrc) in `bun lint` | MIT |
| Error messages of [`ajv`](https://github.com/ajv-validator/ajv), [`acorn`](https://github.com/acornjs/acorn) and [`optionator`](https://github.com/gkz/optionator), and lists in [`globals`](https://github.com/sindresorhus/globals) and [`is-core-module`](https://github.com/inspect-js/is-core-module) in `bun lint` | MIT |
| Error messages of [`espree`](https://github.com/eslint/js/tree/main/packages/espree) in `bun lint` | BSD 2-Clause |
| `JSON.parse` error messages of [V8](https://github.com/v8/v8) in `bun lint` | BSD 3-Clause |
| Ports of parts of [`@eslint/plugin-kit`, `@eslint/config-array`, `@eslint/config-helpers` and `@eslint/compat`](https://github.com/eslint/rewrite) in `bun lint` | Apache 2.0 |
| Port of the pattern-to-regular-expression table of [`ignore`](https://github.com/kaelzhang/node-ignore) in `bun lint` and `bun fmt` | MIT |
| Ports of [`is-glob`](https://github.com/micromatch/is-glob) and [`is-extglob`](https://github.com/jonschlinkert/is-extglob) in `bun lint` and `bun fmt` | MIT |
| Port of [`glob-parent`](https://github.com/gulpjs/glob-parent) in `bun lint` and `bun fmt` | ISC |
| Ports of [`eslint-plugin-react-hooks`](https://github.com/facebook/react/tree/main/packages/eslint-plugin-react-hooks), [`eslint-plugin-import`](https://github.com/import-js/eslint-plugin-import), [`eslint-plugin-n`](https://github.com/eslint-community/eslint-plugin-n), [`eslint-plugin-es-x`](https://github.com/eslint-community/eslint-plugin-es-x), [`eslint-plugin-react`](https://github.com/jsx-eslint/eslint-plugin-react) and [`eslint-plugin-prettier`](https://github.com/prettier/eslint-plugin-prettier) in `bun lint` (including `eslint-plugin-n` Node.js version tables and functions from [`jsx-ast-utils`](https://github.com/jsx-eslint/jsx-ast-utils) and [`prettier-linter-helpers`](https://github.com/prettier/prettier-linter-helpers)) | MIT |
| Text diff in `bun test` and `prettier/prettier` rule: parts of [`diff-match-patch`](https://github.com/google/diff-match-patch) and [`fast-diff`](https://github.com/jhchen/fast-diff) | Apache 2.0 |
| `Bun.diff` ports of [`diff`](https://github.com/kpdecker/jsdiff) | BSD 3-Clause |
| ZIP classes of `node:zlib`: port of [Node.js](https://github.com/nodejs/node) (`src/zip` uses its error messages) | MIT |
| `bun lint` ports of [`oxlint`](https://github.com/oxc-project/oxc), [`tsgolint`](https://github.com/oxc-project/tsgolint), `oxc_jsdoc` and `oxc_react_compiler` | MIT |
| Rules ported by oxlint from [`eslint-plugin-unicorn`](https://github.com/sindresorhus/eslint-plugin-unicorn), [`eslint-plugin-react-perf`](https://github.com/cvazac/eslint-plugin-react-perf), [`eslint-plugin-jsx-a11y`](https://github.com/jsx-eslint/eslint-plugin-jsx-a11y), [`@next/eslint-plugin-next`](https://github.com/vercel/next.js/tree/canary/packages/eslint-plugin-next), [`eslint-plugin-n`](https://github.com/eslint-community/eslint-plugin-n), [`eslint-plugin-jest`](https://github.com/jest-community/eslint-plugin-jest) and [`@vitest/eslint-plugin`](https://github.com/vitest-dev/eslint-plugin-vitest) | MIT |
| `promise` rules ported by oxlint from [`eslint-plugin-promise`](https://github.com/eslint-community/eslint-plugin-promise) | ISC |
| ARIA tables of `jsx-a11y` rules from [`aria-query`](https://github.com/A11yance/aria-query) (via oxlint) | Apache 2.0 |
| `bun fmt` port of [Prettier](https://github.com/prettier/prettier) | MIT |
| `bun fmt` ports of [`oxc_formatter`](https://github.com/oxc-project/oxc/tree/main/crates/oxc_formatter) and [Biome](https://github.com/biomejs/biome) (via `oxc_formatter_core`) | MIT |
| `bun fmt` ports of [`postcss`](https://github.com/postcss/postcss), [`postcss-scss`](https://npmjs.com/package/postcss-scss), [`postcss-less`](https://npmjs.com/package/postcss-less), [`postcss-selector-parser`](https://github.com/postcss/postcss-selector-parser), [`postcss-media-query-parser`](https://github.com/dryoma/postcss-media-query-parser), [`postcss-values-parser`](https://npmjs.com/package/postcss-values-parser), [`angular-html-parser`](https://npmjs.com/package/angular-html-parser), [`graphql-js`](https://github.com/graphql/graphql-js), [`@glimmer/syntax`](https://github.com/glimmerjs/glimmer-vm), [`simple-html-tokenizer`](https://github.com/tildeio/simple-html-tokenizer) and [`@angular/compiler`](https://github.com/angular/angular), and parts of [`yaml-unist-parser`](https://npmjs.com/package/yaml-unist-parser) and [`angular-estree-parser`](https://npmjs.com/package/angular-estree-parser) | MIT |
| `bun fmt` port of [`@handlebars/parser`](https://github.com/handlebars-lang/handlebars-parser) and one file of [`yaml`](https://npmjs.com/package/yaml) | ISC |
| Import sorting in `bun fmt`: ports of [`@trivago/prettier-plugin-sort-imports`](https://github.com/trivago/prettier-plugin-sort-imports), [`@ianvs/prettier-plugin-sort-imports`](https://github.com/ianvs/prettier-plugin-sort-imports), and `organizeImports.ts` in [TypeScript](https://github.com/microsoft/TypeScript) | Apache 2.0 |
| `bun fmt` ports of [`jest-docblock`](https://github.com/jestjs/jest/tree/main/packages/jest-docblock), [`sort-package-json`](https://crates.io/crates/sort-package-json), [`oxc-toml`](https://crates.io/crates/oxc-toml), and parts of [`@babel/generator`](https://github.com/babel/babel), [`micromark`](https://github.com/micromark/micromark) and [`editorconfig-without-wasm`](https://github.com/fisker/editorconfig-core-js-without-wasm); character width tables generated from [`emoji-regex`](https://github.com/mathiasbynens/emoji-regex), [`get-east-asian-width`](https://github.com/sindresorhus/get-east-asian-width) and [`narrow-emojis`](https://npmjs.com/package/narrow-emojis) | MIT |
| Tailwind class sorting in `bun fmt`: port of parts of [`prettier-plugin-tailwindcss`](https://github.com/tailwindlabs/prettier-plugin-tailwindcss) | MIT |
| Svelte formatting in `bun fmt`: port of [`prettier-plugin-svelte`](https://github.com/sveltejs/prettier-plugin-svelte) and template parser of [Svelte](https://github.com/sveltejs/svelte) | MIT |
| `package.json` sorting with `prettier-plugin-packagejson`: port of [`sort-package-json`](https://github.com/keithamus/sort-package-json) and list in [`git-hooks-list`](https://github.com/fisker/git-hooks-list) | MIT |

### Polyfills embedded in Bun

All 23 polyfills listed in Bun `bun-v1.5.0` `LICENSE.md` are MIT-licensed:

| Package | Licence |
|---|---|
| [`acorn`](https://github.com/acornjs/acorn) | MIT |
| [`acorn-walk`](https://github.com/acornjs/acorn) | MIT |
| [`assert`](https://npmjs.com/package/assert) | MIT |
| [`browserify-zlib`](https://npmjs.com/package/browserify-zlib) | MIT |
| [`buffer`](https://npmjs.com/package/buffer) | MIT |
| [`constants-browserify`](https://npmjs.com/package/constants-browserify) | MIT |
| [`crypto-browserify`](https://npmjs.com/package/crypto-browserify) | MIT |
| [`domain-browser`](https://npmjs.com/package/domain-browser) | MIT |
| [`events`](https://npmjs.com/package/events) | MIT |
| [`https-browserify`](https://npmjs.com/package/https-browserify) | MIT |
| [`os-browserify`](https://npmjs.com/package/os-browserify) | MIT |
| [`path-browserify`](https://npmjs.com/package/path-browserify) | MIT |
| [`process`](https://npmjs.com/package/process) | MIT |
| [`punycode`](https://npmjs.com/package/punycode) | MIT |
| [`querystring-es3`](https://npmjs.com/package/querystring-es3) | MIT |
| [`stream-browserify`](https://npmjs.com/package/stream-browserify) | MIT |
| [`stream-http`](https://npmjs.com/package/stream-http) | MIT |
| [`string_decoder`](https://npmjs.com/package/string_decoder) | MIT |
| [`timers-browserify`](https://npmjs.com/package/timers-browserify) | MIT |
| [`tty-browserify`](https://npmjs.com/package/tty-browserify) | MIT |
| [`url`](https://npmjs.com/package/url) | MIT |
| [`util`](https://npmjs.com/package/util) | MIT |
| [`vm-browserify`](https://npmjs.com/package/vm-browserify) | MIT |

### Type declarations embedded in Bun

The `LICENSE` files of `@types/node` and `undici-types` are embedded next to them in Bun's binary.

| Package | Licence |
|---|---|
| [`@types/node`](https://npmjs.com/package/@types/node) | MIT |
| [`undici-types`](https://npmjs.com/package/undici-types) | MIT |
| [`expect-type`](https://npmjs.com/package/expect-type) (included by `bun-types`) | Apache 2.0 |
| Types from [`jest-mock`](https://npmjs.com/package/jest-mock) (included by `bun-types`) | MIT |

### Additional credits

- Bun's JS transpiler, CSS lexer, and Node.js module resolver source code is a port of [`esbuild`](https://github.com/evanw/esbuild) by `@evanw` (licence not stated in Bun's `LICENSE.md`).
- Credit to `@kipply` for the name "Bun".
