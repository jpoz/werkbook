package main

import (
	"bytes"
	"context"
	"errors"
	"fmt"
	"hash/fnv"
	"io/fs"
	"log"
	"net/http"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"sync"
	"time"
)

// Development reload (-dev with -watch). The server polls the file system:
// the standard library has no file notification, and the trees are small.
//
//   - A change of a Go file builds werkbook.wasm again in the -dev directory.
//   - A change of a file in the -dev directory (an edited script or style
//     sheet, or the new werkbook.wasm) reloads the pages that are open.
//
// The page gets the reload signal as a server-sent event. The server adds
// the script that listens for it to index.html, so the static files do not
// know about this mode.

const (
	devEventsPath      = "/__dev/events"
	staticPollInterval = 400 * time.Millisecond
	goPollInterval     = time.Second
	// tmpSuffix marks a file that is not complete. The wasm build writes
	// such a file and renames it, so a page does not load half a module.
	tmpSuffix = ".tmp"
)

const devReloadScript = `<script>new EventSource(` + `"` + devEventsPath + `"` + `).addEventListener("reload", () => location.reload());</script>` + "\n"

// devReloader sends a reload signal to the pages that listen on
// devEventsPath.
type devReloader struct {
	// done stops the event streams, so that the shutdown of the server does
	// not wait for them.
	done <-chan struct{}

	mu   sync.Mutex
	subs map[chan struct{}]struct{}
}

func newDevReloader(done <-chan struct{}) *devReloader {
	return &devReloader{done: done, subs: make(map[chan struct{}]struct{})}
}

// notify tells each page to load again.
func (d *devReloader) notify() {
	d.mu.Lock()
	defer d.mu.Unlock()
	for ch := range d.subs {
		// A page that has a signal waiting needs no second one.
		select {
		case ch <- struct{}{}:
		default:
		}
	}
}

func (d *devReloader) subscribe() (ch chan struct{}, cancel func()) {
	ch = make(chan struct{}, 1)
	d.mu.Lock()
	d.subs[ch] = struct{}{}
	d.mu.Unlock()
	return ch, func() {
		d.mu.Lock()
		delete(d.subs, ch)
		d.mu.Unlock()
	}
}

// serveEvents is the event stream of one page.
func (d *devReloader) serveEvents(w http.ResponseWriter, r *http.Request) {
	flusher, ok := w.(http.Flusher)
	if !ok {
		http.Error(w, "streaming is not supported", http.StatusInternalServerError)
		return
	}
	ch, cancel := d.subscribe()
	defer cancel()
	w.Header().Set("Content-Type", "text/event-stream")
	w.Header().Set("Cache-Control", "no-cache")
	// The first bytes open the stream in the browser.
	fmt.Fprint(w, ": connected\n\n")
	flusher.Flush()
	for {
		select {
		case <-ch:
			fmt.Fprint(w, "event: reload\ndata: reload\n\n")
			flusher.Flush()
		case <-r.Context().Done():
			return
		case <-d.done:
			return
		}
	}
}

// newDevHandler serves the static files with the reload signal: the event
// stream, and index.html with the script that listens to it.
func newDevHandler(fsys fs.FS, d *devReloader) http.Handler {
	static := newHandler(fsys)
	return http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		if r.Method != http.MethodGet && r.Method != http.MethodHead {
			static.ServeHTTP(w, r)
			return
		}
		switch r.URL.Path {
		case devEventsPath:
			d.serveEvents(w, r)
		case "/", "/index.html":
			page, err := fs.ReadFile(fsys, "index.html")
			if err != nil {
				static.ServeHTTP(w, r)
				return
			}
			w.Header().Set("Content-Type", contentType("index.html"))
			w.Header().Set("Cache-Control", "no-cache")
			_, _ = w.Write(injectReloadScript(page))
		default:
			static.ServeHTTP(w, r)
		}
	})
}

// injectReloadScript puts the reload script before </body>, or at the end
// of a page that has no </body>.
func injectReloadScript(page []byte) []byte {
	script := []byte(devReloadScript)
	i := bytes.LastIndex(page, []byte("</body>"))
	if i < 0 {
		return append(append([]byte(nil), page...), script...)
	}
	out := make([]byte, 0, len(page)+len(script))
	out = append(out, page[:i]...)
	out = append(out, script...)
	return append(out, page[i:]...)
}

// treeStamp returns a value that changes when a file of the tree that keep
// accepts is added, removed or written. skipDir names the directories that
// are not read. A file that goes away during the walk is not an error.
func treeStamp(root string, skipDir func(name string) bool, keep func(name string) bool) (uint64, error) {
	h := fnv.New64a()
	err := filepath.WalkDir(root, func(p string, entry fs.DirEntry, err error) error {
		if err != nil {
			if errors.Is(err, fs.ErrNotExist) && p != root {
				return nil
			}
			return err
		}
		if entry.IsDir() {
			if p != root && skipDir != nil && skipDir(entry.Name()) {
				return filepath.SkipDir
			}
			return nil
		}
		if !entry.Type().IsRegular() || !keep(entry.Name()) {
			return nil
		}
		info, err := entry.Info()
		if err != nil {
			return nil
		}
		fmt.Fprintf(h, "%s\x00%d\x00%d\x00", p, info.ModTime().UnixNano(), info.Size())
		return nil
	})
	return h.Sum64(), err
}

func staticStamp(dir string) (uint64, error) {
	return treeStamp(dir, nil, func(name string) bool { return !strings.HasSuffix(name, tmpSuffix) })
}

// goStamp is the stamp of the Go files that a build of the module reads.
func goStamp(root string) (uint64, error) {
	skip := func(name string) bool {
		return strings.HasPrefix(name, ".") || strings.HasPrefix(name, "_") ||
			name == "node_modules" || name == "testdata" || name == "bin"
	}
	keep := func(name string) bool {
		return name == "go.mod" || (strings.HasSuffix(name, ".go") && !strings.HasSuffix(name, "_test.go"))
	}
	return treeStamp(root, skip, keep)
}

// pollChanges calls onChange each time the stamp is different from the
// stamp of the poll before. It returns when ctx is done.
func pollChanges(ctx context.Context, interval time.Duration, stamp func() (uint64, error), onChange func()) {
	last, lastErr := stamp()
	ticker := time.NewTicker(interval)
	defer ticker.Stop()
	for {
		select {
		case <-ctx.Done():
			return
		case <-ticker.C:
		}
		now, err := stamp()
		if err != nil {
			// A tree that cannot be read is logged one time, not on each poll.
			if lastErr == nil {
				log.Printf("werkbook-web: watch: %v", err)
			}
			lastErr = err
			continue
		}
		if lastErr == nil && now == last {
			continue
		}
		last, lastErr = now, nil
		onChange()
	}
}

// wasmBuilder builds werkbook.wasm of the module in root into outDir.
type wasmBuilder struct {
	root   string // the module root
	outDir string // absolute path of the -dev directory
}

func newWasmBuilder(root, devDir string) (*wasmBuilder, error) {
	for _, need := range []string{"go.mod", filepath.Join("cmd", "web", "wasm")} {
		if _, err := os.Stat(filepath.Join(root, need)); err != nil {
			return nil, fmt.Errorf("-watch: %s is not the repository root: %w", root, err)
		}
	}
	outDir, err := filepath.Abs(devDir)
	if err != nil {
		return nil, fmt.Errorf("-watch: %w", err)
	}
	return &wasmBuilder{root: root, outDir: outDir}, nil
}

// build runs the build of "make web" for the module. On a build error the
// werkbook.wasm that the directory has stays, so the pages keep working.
func (b *wasmBuilder) build(ctx context.Context) error {
	tmp := filepath.Join(b.outDir, "werkbook.wasm"+tmpSuffix)
	// The file is there only when the build did not finish. An error of
	// the removal is not an error of the build.
	defer func() { _ = os.Remove(tmp) }()
	cmd := exec.CommandContext(ctx, "go", "build", "-trimpath", "-ldflags=-s -w", "-o", tmp, "./cmd/web/wasm")
	cmd.Dir = b.root
	cmd.Env = append(os.Environ(), "GOOS=js", "GOARCH=wasm")
	if out, err := cmd.CombinedOutput(); err != nil {
		return fmt.Errorf("%w\n%s", err, bytes.TrimSpace(out))
	}
	return os.Rename(tmp, filepath.Join(b.outDir, "werkbook.wasm"))
}

// startDevReload starts the watch of the -dev directory and of the Go
// files, and returns the handler that sends the reload signal.
func startDevReload(ctx context.Context, fsys fs.FS, devDir, watchRoot string) (http.Handler, error) {
	builder, err := newWasmBuilder(watchRoot, devDir)
	if err != nil {
		return nil, err
	}
	reloader := newDevReloader(ctx.Done())
	go pollChanges(ctx, staticPollInterval, func() (uint64, error) { return staticStamp(devDir) }, func() {
		log.Printf("werkbook-web: static files changed; reloading the pages")
		reloader.notify()
	})
	go pollChanges(ctx, goPollInterval, func() (uint64, error) { return goStamp(watchRoot) }, func() {
		log.Printf("werkbook-web: Go files changed; building werkbook.wasm")
		start := time.Now()
		if err := builder.build(ctx); err != nil {
			if ctx.Err() == nil {
				log.Printf("werkbook-web: build failed: %v", err)
			}
			return
		}
		log.Printf("werkbook-web: built werkbook.wasm in %s", time.Since(start).Round(10*time.Millisecond))
	})
	return newDevHandler(fsys, reloader), nil
}
