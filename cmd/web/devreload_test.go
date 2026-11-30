package main

import (
	"bufio"
	"context"
	"net/http"
	"net/http/httptest"
	"os"
	"path/filepath"
	"strings"
	"testing"
	"testing/fstest"
	"time"
)

func TestInjectReloadScript(t *testing.T) {
	got := string(injectReloadScript([]byte("<html><body><p>x</p></body></html>")))
	want := "<html><body><p>x</p>" + devReloadScript + "</body></html>"
	if got != want {
		t.Errorf("got %q, want %q", got, want)
	}
	// A page with no </body> gets the script at the end, and the input
	// stays as it was.
	page := []byte("<p>x</p>")
	if got := string(injectReloadScript(page)); got != "<p>x</p>"+devReloadScript || string(page) != "<p>x</p>" {
		t.Errorf("page with no </body>: got %q, input %q", got, page)
	}
}

func TestDevHandlerServesIndexWithScriptAndOtherFilesUnchanged(t *testing.T) {
	fsys := fstest.MapFS{
		"index.html":  {Data: []byte("<body>editor</body>")},
		"js/main.js":  {Data: []byte("// main")},
		"style.css":   {Data: []byte("body{}")},
		"other.html":  {Data: []byte("<body>other</body>")},
		"js/core.tmp": {Data: []byte("x")},
	}
	h := newDevHandler(fsys, newDevReloader(make(chan struct{})))
	get := func(path string) (int, string, string) {
		rec := httptest.NewRecorder()
		h.ServeHTTP(rec, httptest.NewRequest(http.MethodGet, path, nil))
		return rec.Code, rec.Header().Get("Content-Type"), rec.Body.String()
	}
	for _, path := range []string{"/", "/index.html"} {
		code, ctype, body := get(path)
		if code != http.StatusOK || ctype != "text/html; charset=utf-8" || body != "<body>editor"+devReloadScript+"</body>" {
			t.Errorf("GET %s = %d, %q, %q", path, code, ctype, body)
		}
	}
	if code, _, body := get("/js/main.js"); code != http.StatusOK || body != "// main" {
		t.Errorf("GET /js/main.js = %d, %q", code, body)
	}
	if _, _, body := get("/other.html"); strings.Contains(body, "EventSource") {
		t.Errorf("a page that is not the index has the script: %q", body)
	}
	rec := httptest.NewRecorder()
	h.ServeHTTP(rec, httptest.NewRequest(http.MethodPost, "/", nil))
	if rec.Code != http.StatusMethodNotAllowed {
		t.Errorf("POST / = %d, want 405", rec.Code)
	}
}

func TestDevEventsSendReloadAndStopWithTheServer(t *testing.T) {
	done := make(chan struct{})
	d := newDevReloader(done)
	srv := httptest.NewServer(newDevHandler(fstest.MapFS{}, d))
	defer srv.Close()

	resp, err := http.Get(srv.URL + devEventsPath)
	if err != nil {
		t.Fatalf("GET events: %v", err)
	}
	defer resp.Body.Close()
	if ctype := resp.Header.Get("Content-Type"); ctype != "text/event-stream" {
		t.Errorf("Content-Type = %q", ctype)
	}
	lines := make(chan string, 16)
	go func() {
		defer close(lines)
		sc := bufio.NewScanner(resp.Body)
		for sc.Scan() {
			lines <- sc.Text()
		}
	}()
	next := func() string {
		t.Helper()
		for {
			select {
			case line, ok := <-lines:
				if !ok {
					return "<closed>"
				}
				if line != "" {
					return line
				}
			case <-time.After(5 * time.Second):
				t.Fatal("no line from the event stream")
			}
		}
	}
	if got := next(); got != ": connected" {
		t.Fatalf("first line = %q", got)
	}
	// Two signals before the page reads give one or two events, not a block.
	d.notify()
	d.notify()
	if got := next(); got != "event: reload" {
		t.Fatalf("event line = %q", got)
	}
	if got := next(); got != "data: reload" {
		t.Fatalf("data line = %q", got)
	}

	// The stream ends when the server stops, with the client still there.
	close(done)
	deadline := time.After(5 * time.Second)
	for {
		select {
		case _, ok := <-lines:
			if !ok {
				d.mu.Lock()
				left := len(d.subs)
				d.mu.Unlock()
				if left != 0 {
					t.Errorf("%d subscribers stay after the stream ended", left)
				}
				return
			}
		case <-deadline:
			t.Fatal("the event stream did not end")
		}
	}
}

func writeFile(t *testing.T, path, text string) {
	t.Helper()
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, []byte(text), 0o644); err != nil {
		t.Fatal(err)
	}
}

func TestStamps(t *testing.T) {
	root := t.TempDir()
	writeFile(t, filepath.Join(root, "go.mod"), "module x")
	writeFile(t, filepath.Join(root, "a.go"), "package a")
	writeFile(t, filepath.Join(root, "sub", "b.go"), "package b")

	stamp := func(fn func(string) (uint64, error)) uint64 {
		t.Helper()
		v, err := fn(root)
		if err != nil {
			t.Fatalf("stamp: %v", err)
		}
		return v
	}
	goBase, staticBase := stamp(goStamp), stamp(staticStamp)
	if stamp(goStamp) != goBase {
		t.Fatal("the stamp of a tree with no change is not stable")
	}

	// Files that a build does not read do not change the Go stamp.
	writeFile(t, filepath.Join(root, "a_test.go"), "package a")
	writeFile(t, filepath.Join(root, "notes.md"), "x")
	writeFile(t, filepath.Join(root, ".git", "c.go"), "package c")
	writeFile(t, filepath.Join(root, "node_modules", "d.go"), "package d")
	writeFile(t, filepath.Join(root, "_examples", "e.go"), "package e")
	writeFile(t, filepath.Join(root, "bin", "f.go"), "package f")
	if stamp(goStamp) != goBase {
		t.Error("a file that the build does not read changed the Go stamp")
	}
	// They are files of the directory, so the static stamp sees them.
	staticNow := stamp(staticStamp)
	if staticNow == staticBase {
		t.Error("new files did not change the static stamp")
	}
	// A file that is not complete does not change the static stamp.
	writeFile(t, filepath.Join(root, "werkbook.wasm"+tmpSuffix), "partial")
	if stamp(staticStamp) != staticNow {
		t.Error("a .tmp file changed the static stamp")
	}

	// A new file, a write with a new size, and a removal change the Go stamp.
	writeFile(t, filepath.Join(root, "sub", "g.go"), "package g")
	added := stamp(goStamp)
	if added == goBase {
		t.Error("a new Go file did not change the stamp")
	}
	writeFile(t, filepath.Join(root, "a.go"), "package a // longer")
	written := stamp(goStamp)
	if written == added {
		t.Error("a write did not change the stamp")
	}
	if err := os.Remove(filepath.Join(root, "sub", "b.go")); err != nil {
		t.Fatal(err)
	}
	if stamp(goStamp) == written {
		t.Error("a removal did not change the stamp")
	}

	if _, err := staticStamp(filepath.Join(root, "missing")); err == nil {
		t.Error("the stamp of a directory that does not exist gave no error")
	}
}

func TestPollChangesCallsOnChangeForEachNewStamp(t *testing.T) {
	ctx, cancel := context.WithCancel(context.Background())
	defer cancel()
	stamps := make(chan uint64, 8)
	for _, v := range []uint64{1, 1, 2, 2, 3} { // the first value is the start state
		stamps <- v
	}
	last := uint64(3)
	changes := make(chan struct{}, 8)
	go pollChanges(ctx, time.Millisecond, func() (uint64, error) {
		select {
		case v := <-stamps:
			last = v
		default:
		}
		return last, nil
	}, func() { changes <- struct{}{} })

	for i := 0; i < 2; i++ {
		select {
		case <-changes:
		case <-time.After(5 * time.Second):
			t.Fatalf("change %d did not come", i+1)
		}
	}
	select {
	case <-changes:
		t.Error("a change with no new stamp")
	case <-time.After(50 * time.Millisecond):
	}
}

func TestWatchFlagChecks(t *testing.T) {
	if err := run("127.0.0.1:0", "", "."); err == nil || !strings.Contains(err.Error(), "-watch needs -dev") {
		t.Errorf("-watch with no -dev: error = %v", err)
	}
	// A directory that is not the repository root.
	dir := t.TempDir()
	if _, err := newWasmBuilder(dir, dir); err == nil || !strings.Contains(err.Error(), "not the repository root") {
		t.Errorf("newWasmBuilder on a directory with no module: error = %v", err)
	}
	b, err := newWasmBuilder(filepath.Join("..", ".."), dir)
	if err != nil {
		t.Fatalf("newWasmBuilder on the repository root: %v", err)
	}
	if !filepath.IsAbs(b.outDir) {
		t.Errorf("outDir %q is not absolute", b.outDir)
	}
}
