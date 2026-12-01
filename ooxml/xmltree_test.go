package ooxml

import (
	"archive/zip"
	"bytes"
	"io"
	"io/fs"
	"path/filepath"
	"strings"
	"testing"
)

// chartCorpus returns the workbooks of testdata/charts: files that
// applications other than werkbook made. See testdata/charts/README.md.
func chartCorpus(t *testing.T) []string {
	t.Helper()
	var files []string
	err := filepath.WalkDir(filepath.Join("..", "testdata", "charts"), func(path string, d fs.DirEntry, err error) error {
		if err != nil {
			return err
		}
		if !d.IsDir() && strings.EqualFold(filepath.Ext(path), ".xlsx") {
			files = append(files, path)
		}
		return nil
	})
	if err != nil {
		t.Fatalf("walk testdata/charts: %v", err)
	}
	if len(files) == 0 {
		t.Fatal("testdata/charts has no workbooks")
	}
	return files
}

// zipParts returns the entries of a workbook by name.
func zipParts(t *testing.T, path string) map[string][]byte {
	t.Helper()
	zr, err := zip.OpenReader(path)
	if err != nil {
		t.Fatalf("open %s: %v", path, err)
	}
	defer zr.Close()
	out := make(map[string][]byte, len(zr.File))
	for _, zf := range zr.File {
		rc, err := zf.Open()
		if err != nil {
			t.Fatalf("%s: open %s: %v", path, zf.Name, err)
		}
		data, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			t.Fatalf("%s: read %s: %v", path, zf.Name, err)
		}
		out[zf.Name] = data
	}
	return out
}

func isXMLPart(name string) bool {
	return strings.HasSuffix(name, ".xml") || strings.HasSuffix(name, ".rels") || strings.HasSuffix(name, ".vml")
}

// trickyXML has forms that a serialiser that builds the text again would
// change: quotation marks, entities, white space in tags, CDATA, comments,
// processing instructions, CRLF and the two forms of an empty element.
const trickyXML = "\xef\xbb\xbf<?xml version='1.0' encoding=\"UTF-8\"?>\r\n" +
	"<!-- before the root -->\r\n" +
	"<root xmlns='urn:a'  xmlns:p = \"urn:p\"\r\n      p:attr='a &amp; b &#10; &lt;c&gt; \"q\"'>\r\n" +
	"  <p:empty/><p:empty ></p:empty><p:empty\t/>\r\n" +
	"  <text>one &amp; two &#x41; &quot;three&quot; 'four' > five</text>\r\n" +
	"  <![CDATA[ <not> & markup ]]>\r\n" +
	"  <?pi some data?><!-- a comment with <tags> -->\r\n" +
	"  <mixed>head<b>bold</b>tail</mixed>\r\n" +
	"</root>\r\n<!-- after the root -->\n"

func TestXMLTreeRoundTripIsByteExact(t *testing.T) {
	docs := map[string][]byte{"tricky": []byte(trickyXML)}
	for _, file := range chartCorpus(t) {
		for name, data := range zipParts(t, file) {
			if isXMLPart(name) {
				docs[filepath.Base(filepath.Dir(file))+"/"+filepath.Base(file)+":"+name] = data
			}
		}
	}
	if len(docs) < 10 {
		t.Fatalf("only %d XML parts to test", len(docs))
	}
	for name, data := range docs {
		doc, err := parseXMLDoc(data)
		if err != nil {
			t.Errorf("%s: parse: %v", name, err)
			continue
		}
		if got := doc.bytes(); !bytes.Equal(got, data) {
			t.Errorf("%s: the part changed in a parse and a write:\n got %q\nwant %q", name, got, data)
		}
		if got := doc.clone().bytes(); !bytes.Equal(got, data) {
			t.Errorf("%s: the copy of the part is not the part", name)
		}
	}
}

func TestXMLTreeRejectsPartsItCannotKeep(t *testing.T) {
	for name, data := range map[string]string{
		"empty":            "",
		"no root":          "<?xml version=\"1.0\"?>\n",
		"not closed":       "<a><b></b>",
		"wrong end tag":    "<a><b></a></b>",
		"end with no tag":  "</a>",
		"two roots":        "<a/><b/>",
		"text at top":      "<a/>text",
		"bad entity":       "<a>&nope;</a>",
		"other encoding":   "<?xml version=\"1.0\" encoding=\"ISO-8859-1\"?><a/>",
		"attribute broken": "<a b=></a>",
	} {
		if _, err := parseXMLDoc([]byte(data)); err == nil {
			t.Errorf("%s: parseXMLDoc(%q): no error", name, data)
		}
	}
}

func TestXMLTreeChangeKeepsTheOtherBytes(t *testing.T) {
	doc, err := parseXMLDoc([]byte(trickyXML))
	if err != nil {
		t.Fatal(err)
	}
	root := doc.root

	// No change: a set of the value that the node has keeps the source.
	root.child("text").setText(root.child("text").text())
	root.setAttr("xmlns", "urn:a")
	if got := doc.bytes(); string(got) != trickyXML {
		t.Fatalf("a set with no change gave a different part:\n%q", got)
	}

	root.child("text").setText(`six & "seven" <eight>`)
	want := strings.Replace(trickyXML,
		"<text>one &amp; two &#x41; &quot;three&quot; 'four' > five</text>",
		"<text>six &amp; &#34;seven&#34; &lt;eight&gt;</text>", 1)
	if got := string(doc.bytes()); got != want {
		t.Fatalf("after setText:\n got %q\nwant %q", got, want)
	}

	// An attribute change writes the start tag again, and only that tag.
	mixed := root.child("mixed")
	mixed.setAttr("k", "v\n\"1\"")
	want = strings.Replace(want, "<mixed>head", "<mixed k=\"v&#xA;&#34;1&#34;\">head", 1)
	if got := string(doc.bytes()); got != want {
		t.Fatalf("after setAttr:\n got %q\nwant %q", got, want)
	}

	// A child for an element that was <a/> in the source.
	empty := root.child("empty")
	empty.append(&xmlNode{kind: xmlElement, prefix: "p", local: "new"})
	want = strings.Replace(want, "<p:empty/>", "<p:empty><p:new/></p:empty>", 1)
	if got := string(doc.bytes()); got != want {
		t.Fatalf("after append:\n got %q\nwant %q", got, want)
	}

	if !mixed.remove(mixed.child("b")) {
		t.Fatal("remove: not a child")
	}
	want = strings.Replace(want, "head<b>bold</b>tail</mixed>", "headtail</mixed>", 1)
	if got := string(doc.bytes()); got != want {
		t.Fatalf("after remove:\n got %q\nwant %q", got, want)
	}

	// The result is a part that the parser reads, with the same content.
	again, err := parseXMLDoc(doc.bytes())
	if err != nil {
		t.Fatalf("parse of the changed part: %v", err)
	}
	if got, _ := again.root.child("mixed").attr("k"); got != "v\n\"1\"" {
		t.Errorf("attribute after a write and a parse = %q", got)
	}
	if got := again.root.child("text").text(); got != `six & "seven" <eight>` {
		t.Errorf("text after a write and a parse = %q", got)
	}
}

func TestXMLTreeCloneIsIndependent(t *testing.T) {
	doc, err := parseXMLDoc([]byte(trickyXML))
	if err != nil {
		t.Fatal(err)
	}
	copied := doc.clone()
	copied.root.child("text").setText("changed")
	copied.root.child("mixed").setAttr("k", "v")
	if got := string(doc.bytes()); got != trickyXML {
		t.Errorf("a change to the copy changed the source:\n%q", got)
	}
	if copied.root.child("mixed").parent != copied.root {
		t.Error("the parent of a node of the copy is not in the copy")
	}
}

func TestXMLTreeNamespaces(t *testing.T) {
	doc, err := parseXMLDoc([]byte(`<c:a xmlns:c="urn:c" xmlns:r="urn:r" xmlns="urn:d">` +
		`<c:b xmlns:c="urn:inner" r:id="rId7" id="plain"><leaf/></c:b></c:a>`))
	if err != nil {
		t.Fatal(err)
	}
	root := doc.root
	b := root.child("b")
	leaf := b.child("leaf")
	if got := root.namespace(); got != "urn:c" {
		t.Errorf("namespace of the root = %q", got)
	}
	if got := b.namespace(); got != "urn:inner" {
		t.Errorf("namespace of an element with a nearer declaration = %q", got)
	}
	if got := leaf.namespace(); got != "urn:d" {
		t.Errorf("namespace of an element with no prefix = %q", got)
	}
	if got, ok := b.attrNS("id", "urn:other", "urn:r"); !ok || got != "rId7" {
		t.Errorf("attrNS = %q, %v", got, ok)
	}
	if got, ok := b.attr("id"); !ok || got != "plain" {
		t.Errorf("attr prefers the attribute with no prefix: %q, %v", got, ok)
	}
	if _, ok := root.attr("c"); ok {
		t.Error("attr gave a namespace declaration")
	}
	if got, ok := leaf.prefixFor("urn:r"); !ok || got != "r" {
		t.Errorf("prefixFor(urn:r) = %q, %v", got, ok)
	}
	// "c" has a different namespace at the leaf, so urn:c has no prefix.
	if got, ok := leaf.prefixFor("urn:c"); ok {
		t.Errorf("prefixFor a namespace whose prefix has a nearer declaration = %q", got)
	}
	if got, ok := leaf.prefixFor("urn:d"); !ok || got != "" {
		t.Errorf("prefixFor the default namespace = %q, %v", got, ok)
	}
}

func TestXMLTreeInsertOrdered(t *testing.T) {
	order := []string{"a", "b", "c", "d"}
	for _, tc := range []struct{ src, add, want string }{
		{"<r><a/><d/></r>", "b", "<r><a/><b/><d/></r>"},
		{"<r><a/><b/></r>", "d", "<r><a/><b/><d/></r>"},
		{"<r><c/></r>", "a", "<r><a/><c/></r>"},
		{"<r/>", "c", "<r><c/></r>"},
		// A child that is not in the order does not move.
		{"<r><a/><ext/><d/></r>", "c", "<r><a/><ext/><c/><d/></r>"},
		// A second child with the same name goes after the first.
		{"<r><a/><b id=\"1\"/><c/></r>", "b", "<r><a/><b id=\"1\"/><b/><c/></r>"},
		// White space before the end tag stays at the end.
		{"<r>\n  <a/>\n</r>", "b", "<r>\n  <a/><b/>\n</r>"},
	} {
		doc, err := parseXMLDoc([]byte(tc.src))
		if err != nil {
			t.Fatal(err)
		}
		doc.root.insertOrdered(&xmlNode{kind: xmlElement, local: tc.add}, order)
		if got := string(doc.bytes()); got != tc.want {
			t.Errorf("insertOrdered(%s) in %s = %s, want %s", tc.add, tc.src, got, tc.want)
		}
	}
}
