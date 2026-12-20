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

The optional [JavaScript guest](docs/programs.md) runs programs in QuickJS compiled to WebAssembly. The default build leaves the guest out, so these packages are bundled only when an operator builds with that feature.
The build takes these packages from npm at the versions pinned in the lockfile. The repository contains no copy of the interpreter or any other binary.

| Package | Version | Use |
| --- | --- | --- |
| [`quickjs-emscripten-core`](https://registry.npmjs.org/quickjs-emscripten-core/-/quickjs-emscripten-core-0.32.0.tgz) | 0.32.0 | Host bindings bundled into the guest Worker |
| [`@jitl/quickjs-wasmfile-release-sync`](https://registry.npmjs.org/@jitl/quickjs-wasmfile-release-sync/-/quickjs-wasmfile-release-sync-0.32.0.tgz) | 0.32.0 | Loader glue and the QuickJS WebAssembly binary |
| [`@jitl/quickjs-ffi-types`](https://registry.npmjs.org/@jitl/quickjs-ffi-types/-/quickjs-ffi-types-0.32.0.tgz) | 0.32.0 | Type definitions required by both packages |

The binary package states that it contains [QuickJS 2025-09-13 at revision f1139494](https://github.com/bellard/quickjs/commit/f1139494d18a2053630c5ed3384a42bb70db3c53).
The [build](scripts/meter-quickjs.mjs) accepts that binary only at a pinned SHA-256 digest and adds an instruction counter to it. A Worker built with the guest therefore contains a modified QuickJS binary.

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

## Packages bundled into built Workers

The repository contains no third-party package source. `npm run build` bundles the packages below from the locked npm versions into Worker scripts, so a deployed or redistributed build carries their code. The list is the runtime dependencies declared by the workspaces. Development tools such as Wrangler, esbuild and TypeScript stay out of the bundles.

| Package | Version | License | Bundled into |
| --- | --- | --- | --- |
| [`jose`](https://registry.npmjs.org/jose/-/jose-6.3.1.tgz) | 6.3.1 | MIT | Productivity Connector and the optional example |
| [`zod`](https://registry.npmjs.org/zod/-/zod-4.6.7.tgz) | 4.6.7 | MIT | Productivity Connector |
| [`@modelcontextprotocol/sdk`](https://registry.npmjs.org/@modelcontextprotocol/sdk/-/sdk-1.32.3.tgz) | 1.32.3 | MIT | Productivity Connector |

The QuickJS packages above are bundled only into a build that enables the optional guest. The optional [starter template](examples/entra-mcp/README.md) is built separately and bundles only `jose`.

### jose 6.3.1

License file shipped in the package

```text
The MIT License (MIT)

Copyright (c) 2018 Filip Skokan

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

### zod 4.6.7

License file shipped in the package

```text
MIT License

Copyright (c) 2025 Colin McDonnell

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

### @modelcontextprotocol/sdk 1.32.3

License file shipped in the package

```text
MIT License

Copyright (c) 2024 Anthropic, PBC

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

## Checking this file against a build

Use Node 26 from a clean checkout. These commands need no account or credentials.

```sh
npm ci --ignore-scripts
node scripts/guest.mjs
npm run build
shasum -a 256 node_modules/@jitl/quickjs-wasmfile-release-sync/dist/emscripten-module.wasm apps/m365/dist/quickjs.wasm
node --test scripts/meter-quickjs.test.mjs scripts/verify-quickjs.test.mjs scripts/guest.test.mjs
```

- For a build with the optional guest, the two digests must equal the values pinned in the [metering step](scripts/meter-quickjs.mjs). The build fails on any other interpreter binary or output.
- Build twice and compare SHA-256 digests of the files under `dist`. The Worker scripts and the interpreter binary should match.
- Each Fluent icon path in the [icon module](apps/m365/src/workload-icons.ts) equals the single path in the listed file of the published package.
- `npm ls --omit=dev --all` lists every runtime dependency in the lockfile. Most of them support the Node server transports of the MCP SDK and are left out of the Worker bundles.

Generated files under `dist` are build output. They are ignored by Git and never committed.

## Microsoft Graph metadata

[Discovery data](packages/graph/src/endpoints.json) combines Microsoft Graph
delegated work permissions with versioned method and path templates. To rebuild
offline, save the following inputs under the listed names in one directory
and run `node packages/graph/generate.mjs <directory>`. The generator checks
the pinned SHA-256 digests. Updating an input requires reviewing and replacing
its digest and source link together.

- [devx-permissions.json](https://raw.githubusercontent.com/microsoftgraph/microsoft-graph-devx-content/bcb5be07d6edd0a30357c0bac2cb0fe7134d8a15/permissions/new/permissions.json) ([license](https://github.com/microsoftgraph/microsoft-graph-devx-content/blob/bcb5be07d6edd0a30357c0bac2cb0fe7134d8a15/LICENSE))
- [v1.0.yaml](https://raw.githubusercontent.com/microsoftgraph/msgraph-metadata/3b4f454d217534ce29fe01d4132dd17a3ce3f415/openapi/v1.0/openapi.yaml) and [beta.yaml](https://raw.githubusercontent.com/microsoftgraph/msgraph-metadata/3b4f454d217534ce29fe01d4132dd17a3ce3f415/openapi/beta/openapi.yaml) ([license](https://github.com/microsoftgraph/msgraph-metadata/blob/3b4f454d217534ce29fe01d4132dd17a3ce3f415/LICENSE))

For default-drive items the generator keeps the selector named by the
permissions source and matches its suffix to the versioned drive operation.
Microsoft documents these forms for [worksheets](https://learn.microsoft.com/en-us/graph/api/worksheet-list?view=graph-rest-1.0)
and [folder children](https://learn.microsoft.com/en-us/graph/api/driveitem-list-children?view=graph-rest-1.0),
including the v1.0 root selector. Requests run as supplied.

```text
MIT License

Copyright (c) 2018 Microsoft Graph
Copyright (c) 2020 Microsoft Graph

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
