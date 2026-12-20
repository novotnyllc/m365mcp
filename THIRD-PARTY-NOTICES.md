# Third-party notices

## Microsoft Fluent UI System Icons

[Workload icons](apps/m365/src/workload-icons.ts) use the unmodified path data from
[`@fluentui/svg-icons@1.1.348`](https://registry.npmjs.org/@fluentui/svg-icons/-/svg-icons-1.1.348.tgz)
at [Microsoft source revision 953b27c](https://github.com/microsoft/fluentui-system-icons/tree/953b27cf2619d09f10a700ab48f11f423140e1aa).
The inline SVG wrappers set the size, CSS class, inherited color and accessibility attributes.

| Picker entry | Package file |
| --- | --- |
| mail | `icons/mail_24_regular.svg` |
| calendar | `icons/calendar_24_regular.svg` |
| people | `icons/people_24_regular.svg` |
| tasks | `icons/task_list_ltr_24_regular.svg` |
| teams | `icons/chat_multiple_24_regular.svg` |
| meetings | `icons/video_24_regular.svg` |
| files | `icons/folder_24_regular.svg` |
| excel | `icons/table_24_regular.svg` |
| sharepoint | `icons/organization_24_regular.svg` |
| onenote | `icons/notebook_24_regular.svg` |
| Fallback | `icons/apps_24_regular.svg` |
| Disclosure | `icons/chevron_right_16_regular.svg` |

[Upstream license](https://github.com/microsoft/fluentui-system-icons/blob/953b27cf2619d09f10a700ab48f11f423140e1aa/LICENSE)

```text
MIT License

Copyright (c) 2020 Microsoft Corporation

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

## QuickJS and quickjs-emscripten

The optional [JavaScript guest](docs/programs.md#interpreter-and-budgets) runs programs in QuickJS compiled to WebAssembly.
The build takes these packages from npm at the versions pinned in the lockfile. The repository contains no copy of the interpreter or any other binary.

| Package | Version | Use |
| --- | --- | --- |
| [`quickjs-emscripten-core`](https://registry.npmjs.org/quickjs-emscripten-core/-/quickjs-emscripten-core-0.32.0.tgz) | 0.32.0 | Host bindings bundled into the guest Worker |
| [`@jitl/quickjs-wasmfile-release-sync`](https://registry.npmjs.org/@jitl/quickjs-wasmfile-release-sync/-/quickjs-wasmfile-release-sync-0.32.0.tgz) | 0.32.0 | Loader glue and the QuickJS WebAssembly binary |
| [`@jitl/quickjs-ffi-types`](https://registry.npmjs.org/@jitl/quickjs-ffi-types/-/quickjs-ffi-types-0.32.0.tgz) | 0.32.0 | Type definitions required by both packages |

The binary package states that it contains [QuickJS 2025-09-13 at revision f1139494](https://github.com/bellard/quickjs/commit/f1139494d18a2053630c5ed3384a42bb70db3c53).
The [build](scripts/meter-quickjs.mjs) accepts that binary only at a pinned SHA-256 digest and adds an instruction counter to it. A deployed guest therefore contains a modified QuickJS binary.

[quickjs-emscripten](https://github.com/justjake/quickjs-emscripten) license, as shipped in each package

```text
The MIT License

quickjs-emscripten copyright (c) 2019-2024 Jake Teton-Landis

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

QuickJS license, as shipped in the binary package

```text
QuickJS Javascript Engine

Copyright (c) 2017-2021 Fabrice Bellard
Copyright (c) 2017-2021 Charlie Gordon

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in
all copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL
THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN
THE SOFTWARE.
```

## Binaryen

The build uses [`binaryen@132.0.0`](https://registry.npmjs.org/binaryen/-/binaryen-132.0.0.tgz) to rewrite the QuickJS binary. It is a development dependency under the [Apache License 2.0](https://www.apache.org/licenses/LICENSE-2.0).
Binaryen runs only at build time. Neither the repository nor a deployed Worker contains Binaryen code.
