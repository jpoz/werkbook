// Package web has the in-browser XLSX editor: the files of the page, and in
// its subdirectories the code of the WebAssembly module that runs the
// werkbook library in the browser.
//
//   - static/ has the page: index.html, the scripts and the style sheets.
//     "make web" adds the build outputs werkbook.wasm and wasm_exec.js.
//   - wasm/ is the GOOS=js GOARCH=wasm entry point of the module.
//   - internal/bridge/ has the session logic of the module, in pure Go.
//   - smoke/ has the Node test of the JavaScript API of the module.
//
// The server for the editor is the command cmd/web. See README.md in this
// directory.
package web

import (
	"embed"
	"io/fs"
)

// The directory is embedded, not the build outputs in it. This keeps
// "go build ./..." valid when werkbook.wasm is not built.
//
//go:embed static
var static embed.FS

// Static returns the files of the editor as they were when the program was
// built, with index.html at the root. The build outputs werkbook.wasm and
// wasm_exec.js are in it only if "make web" made them before the build.
func Static() fs.FS {
	sub, err := fs.Sub(static, "static")
	if err != nil {
		// The path is a constant that is valid, so fs.Sub cannot fail.
		panic(err)
	}
	return sub
}
