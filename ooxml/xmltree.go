package ooxml

import (
	"bytes"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"strconv"
	"strings"
)

// xmlNodeKind is the kind of a node of an XML tree.
type xmlNodeKind uint8

const (
	xmlElement xmlNodeKind = iota
	xmlText
	// xmlOther is a comment, a processing instruction or a directive. The
	// tree keeps its bytes and does not read it.
	xmlOther
)

// xmlAttr is one attribute of an element, with the prefix that the part
// has for it. A namespace declaration is an attribute: xmlns:c has the
// prefix "xmlns" and the local name "c", and the default namespace has no
// prefix and the local name "xmlns".
type xmlAttr struct {
	prefix string
	local  string
	value  string
}

// xmlNode is one node of a parsed XML part.
//
// The tree is lossless: each node keeps the bytes that the part has for it,
// and the serialiser writes these bytes for a node that did not change. A
// change to the name or the attributes of an element discards the bytes of
// the tags of that element only, and a new node has no source bytes, so a
// part with one change is the same as the source part in all other bytes.
//
// Lookups are by local name, so they do not depend on the namespace prefixes
// of the part. They are safe on a nil node, so they can be chained.
type xmlNode struct {
	kind     xmlNodeKind
	prefix   string // element: the namespace prefix, "" for none
	local    string // element: the local name
	attrs    []xmlAttr
	children []*xmlNode
	parent   *xmlNode
	// value is the text of a text node, with entities decoded.
	value string
	// raw is the source of the node: the start tag of an element, or the
	// full text of the other kinds. rawEnd is the end tag of an element
	// (empty for <a/>). nil raw = the node changed, or it is new.
	raw    []byte
	rawEnd []byte
}

// xmlDoc is a parsed XML part: the nodes before the root element (the XML
// declaration, for example), the root element and the nodes after it.
type xmlDoc struct {
	nodes []*xmlNode
	root  *xmlNode
}

// parseXMLDoc parses an XML part. It fails for a part that is not
// well-formed, that has no root element, or that has an encoding other than
// UTF-8.
func parseXMLDoc(data []byte) (*xmlDoc, error) {
	nodes, err := parseXMLNodes(data)
	if err != nil {
		return nil, err
	}
	doc := &xmlDoc{nodes: nodes}
	for _, n := range nodes {
		switch n.kind {
		case xmlElement:
			if doc.root != nil {
				return nil, errors.New("xml: more than one root element")
			}
			doc.root = n
		case xmlText:
			if strings.TrimLeft(n.value, "\ufeff \t\r\n") != "" {
				return nil, errors.New("xml: text outside the root element")
			}
		}
	}
	if doc.root == nil {
		return nil, errors.New("xml: no root element")
	}
	return doc, nil
}

// parseXMLFragment parses a sequence of nodes that does not have to be one
// element: the output of xmlBuf, for example. Prefixes do not have to be
// declared in the fragment.
func parseXMLFragment(data []byte) ([]*xmlNode, error) {
	return parseXMLNodes(data)
}

func parseXMLNodes(data []byte) ([]*xmlNode, error) {
	dec := xml.NewDecoder(bytes.NewReader(data))
	var top []*xmlNode
	var stack []*xmlNode
	add := func(n *xmlNode) {
		if len(stack) == 0 {
			top = append(top, n)
			return
		}
		parent := stack[len(stack)-1]
		n.parent = parent
		parent.children = append(parent.children, n)
	}

	prev := int64(0)
	for {
		// RawToken gives the names with the prefixes of the part, and it
		// does not check that the prefixes are declared.
		tok, err := dec.RawToken()
		off := dec.InputOffset()
		if err == io.EOF {
			break
		}
		if err != nil {
			return nil, err
		}
		raw := data[prev:off:off]
		prev = off

		switch t := tok.(type) {
		case xml.StartElement:
			n := &xmlNode{kind: xmlElement, prefix: t.Name.Space, local: t.Name.Local, raw: raw}
			if len(t.Attr) > 0 {
				n.attrs = make([]xmlAttr, len(t.Attr))
				for i, a := range t.Attr {
					n.attrs[i] = xmlAttr{prefix: a.Name.Space, local: a.Name.Local, value: a.Value}
				}
			}
			add(n)
			stack = append(stack, n)
		case xml.EndElement:
			if len(stack) == 0 {
				return nil, fmt.Errorf("xml: end tag </%s> with no start tag", rawTokenName(t.Name))
			}
			n := stack[len(stack)-1]
			if n.prefix != t.Name.Space || n.local != t.Name.Local {
				return nil, fmt.Errorf("xml: end tag </%s> does not close <%s>", rawTokenName(t.Name), n.name())
			}
			n.rawEnd = raw
			stack = stack[:len(stack)-1]
		case xml.CharData:
			add(&xmlNode{kind: xmlText, value: string(t), raw: raw})
		default:
			add(&xmlNode{kind: xmlOther, raw: raw})
		}
	}
	if len(stack) != 0 {
		return nil, fmt.Errorf("xml: <%s> is not closed", stack[len(stack)-1].name())
	}
	return top, nil
}

// bytes returns the part. A part with no change is the source, byte for
// byte.
func (d *xmlDoc) bytes() []byte {
	var b bytes.Buffer
	for _, n := range d.nodes {
		n.write(&b)
	}
	return b.Bytes()
}

// clone returns a copy of the part that shares no nodes with it.
func (d *xmlDoc) clone() *xmlDoc {
	out := &xmlDoc{nodes: make([]*xmlNode, len(d.nodes))}
	for i, n := range d.nodes {
		out.nodes[i] = n.clone()
		if n == d.root {
			out.root = out.nodes[i]
		}
	}
	return out
}

func (n *xmlNode) write(b *bytes.Buffer) {
	switch n.kind {
	case xmlText:
		if n.raw != nil {
			b.Write(n.raw)
			return
		}
		writeXMLEscaped(b, n.value)
	case xmlOther:
		b.Write(n.raw)
	case xmlElement:
		if n.raw != nil {
			b.Write(n.raw)
			for _, c := range n.children {
				c.write(b)
			}
			b.Write(n.rawEnd)
			return
		}
		name := n.name()
		b.WriteString("<" + name)
		for _, a := range n.attrs {
			b.WriteString(" ")
			if a.prefix != "" {
				b.WriteString(a.prefix + ":")
			}
			b.WriteString(a.local + `="`)
			writeXMLEscaped(b, a.value)
			b.WriteString(`"`)
		}
		if len(n.children) == 0 {
			b.WriteString("/>")
			return
		}
		b.WriteString(">")
		for _, c := range n.children {
			c.write(b)
		}
		b.WriteString("</" + name + ">")
	}
}

// writeXMLEscaped writes text for an attribute value or for element text.
// xml.EscapeText escapes the quote characters and the white space that an
// XML reader would change in an attribute value.
func writeXMLEscaped(b *bytes.Buffer, text string) {
	_ = xml.EscapeText(b, []byte(text))
}

// name returns the name of an element with its prefix, for example "c:ser".
func (n *xmlNode) name() string {
	if n.prefix == "" {
		return n.local
	}
	return n.prefix + ":" + n.local
}

// is reports whether n is an element with the local name.
func (n *xmlNode) is(local string) bool {
	return n != nil && n.kind == xmlElement && n.local == local
}

// elements returns the child elements of n.
func (n *xmlNode) elements() []*xmlNode {
	if n == nil {
		return nil
	}
	out := make([]*xmlNode, 0, len(n.children))
	for _, c := range n.children {
		if c.kind == xmlElement {
			out = append(out, c)
		}
	}
	return out
}

// child returns the first child element with the local name, or nil.
func (n *xmlNode) child(local string) *xmlNode {
	if n == nil {
		return nil
	}
	for _, c := range n.children {
		if c.kind == xmlElement && c.local == local {
			return c
		}
	}
	return nil
}

// path returns the element at the end of a chain of child lookups.
func (n *xmlNode) path(locals ...string) *xmlNode {
	for _, local := range locals {
		n = n.child(local)
	}
	return n
}

// all returns the child elements with the local name.
func (n *xmlNode) all(local string) []*xmlNode {
	if n == nil {
		return nil
	}
	var out []*xmlNode
	for _, c := range n.children {
		if c.kind == xmlElement && c.local == local {
			out = append(out, c)
		}
	}
	return out
}

// attr returns the value of the attribute with the local name. It prefers
// the attribute with no prefix.
func (n *xmlNode) attr(local string) (value string, ok bool) {
	if n == nil {
		return "", false
	}
	for _, a := range n.attrs {
		if a.local != local || a.prefix == "xmlns" || (a.prefix == "" && a.local == "xmlns") {
			continue
		}
		if a.prefix == "" {
			return a.value, true
		}
		if !ok {
			value, ok = a.value, true
		}
	}
	return value, ok
}

// attrNS returns the value of the attribute with the local name in one of
// the namespaces.
func (n *xmlNode) attrNS(local string, namespaces ...string) (string, bool) {
	if n == nil {
		return "", false
	}
	for _, a := range n.attrs {
		if a.local != local || a.prefix == "" || a.prefix == "xmlns" {
			continue
		}
		uri := n.namespaceOf(a.prefix)
		for _, ns := range namespaces {
			if uri == ns {
				return a.value, true
			}
		}
	}
	return "", false
}

// val returns the "val" attribute, the usual form of a chart setting.
func (n *xmlNode) val() string {
	v, _ := n.attr("val")
	return v
}

// text returns the text of the text nodes that are children of n.
func (n *xmlNode) text() string {
	if n == nil {
		return ""
	}
	if len(n.children) == 1 && n.children[0].kind == xmlText {
		return n.children[0].value
	}
	var b strings.Builder
	for _, c := range n.children {
		if c.kind == xmlText {
			b.WriteString(c.value)
		}
	}
	return b.String()
}

// content returns the text of n with no white space at its ends.
func (n *xmlNode) content() string {
	return strings.TrimSpace(n.text())
}

func (n *xmlNode) int64Content() int64 {
	v, _ := strconv.ParseInt(n.content(), 10, 64)
	return v
}

// collectText appends the text of all <local> elements below n.
func (n *xmlNode) collectText(local string, b *strings.Builder) {
	if n == nil {
		return
	}
	for _, c := range n.children {
		if c.kind != xmlElement {
			continue
		}
		if c.local == local {
			b.WriteString(c.text())
			continue
		}
		c.collectText(local, b)
	}
}

// namespaceOf returns the namespace URI that the prefix has at n ("" for the
// default namespace), or "" when the prefix is not declared.
func (n *xmlNode) namespaceOf(prefix string) string {
	for e := n; e != nil; e = e.parent {
		for _, a := range e.attrs {
			if prefix == "" && a.prefix == "" && a.local == "xmlns" {
				return a.value
			}
			if prefix != "" && a.prefix == "xmlns" && a.local == prefix {
				return a.value
			}
		}
	}
	return ""
}

// namespace returns the namespace URI of the element.
func (n *xmlNode) namespace() string {
	if n == nil {
		return ""
	}
	return n.namespaceOf(n.prefix)
}

// prefixFor returns a prefix that has the namespace URI at n. ok is false
// when no prefix in scope has it. The default namespace gives "".
func (n *xmlNode) prefixFor(uri string) (prefix string, ok bool) {
	for e := n; e != nil; e = e.parent {
		for _, a := range e.attrs {
			if a.value != uri {
				continue
			}
			var p string
			switch {
			case a.prefix == "xmlns":
				p = a.local
			case a.prefix == "" && a.local == "xmlns":
				p = ""
			default:
				continue
			}
			// A nearer declaration can give the prefix a different
			// namespace.
			if n.namespaceOf(p) == uri {
				return p, true
			}
		}
	}
	return "", false
}

// touch discards the source bytes of the tags of n, so that the serialiser
// writes the element from its name, attributes and children.
func (n *xmlNode) touch() {
	n.raw, n.rawEnd = nil, nil
}

// childrenChanged keeps the source bytes of the tags of n after a change to
// its list of children, except for an element that was <a/> in the source:
// that form cannot have children.
func (n *xmlNode) childrenChanged() {
	if n.raw != nil && len(n.rawEnd) == 0 {
		n.touch()
	}
}

// setAttr sets the attribute with no prefix and the local name, and adds it
// when the element does not have it.
func (n *xmlNode) setAttr(local, value string) {
	for i := range n.attrs {
		if n.attrs[i].prefix == "" && n.attrs[i].local == local {
			if n.attrs[i].value == value {
				return
			}
			n.attrs[i].value = value
			n.touch()
			return
		}
	}
	n.attrs = append(n.attrs, xmlAttr{local: local, value: value})
	n.touch()
}

// setText makes text the only content of n.
func (n *xmlNode) setText(text string) {
	if len(n.children) == 1 && n.children[0].kind == xmlText && n.children[0].value == text {
		return
	}
	n.children = nil
	if text != "" {
		n.children = []*xmlNode{{kind: xmlText, value: text, parent: n}}
	}
	n.childrenChanged()
}

// index returns the position of c in the children of n, or -1.
func (n *xmlNode) index(c *xmlNode) int {
	for i, x := range n.children {
		if x == c {
			return i
		}
	}
	return -1
}

// insert puts c in the children of n at position i.
func (n *xmlNode) insert(i int, c *xmlNode) {
	i = max(0, min(i, len(n.children)))
	c.parent = n
	n.children = append(n.children, nil)
	copy(n.children[i+1:], n.children[i:])
	n.children[i] = c
	n.childrenChanged()
}

// append puts c at the end of the children of n.
func (n *xmlNode) append(c *xmlNode) {
	n.insert(len(n.children), c)
}

// remove takes c out of the children of n. It reports whether c was a child.
func (n *xmlNode) remove(c *xmlNode) bool {
	i := n.index(c)
	if i < 0 {
		return false
	}
	n.children = append(n.children[:i], n.children[i+1:]...)
	c.parent = nil
	return true
}

// replace puts repl at the position of the child old.
func (n *xmlNode) replace(old, repl *xmlNode) bool {
	i := n.index(old)
	if i < 0 {
		return false
	}
	old.parent = nil
	repl.parent = n
	n.children[i] = repl
	return true
}

// insertOrdered puts the element c in the children of n at the position
// that the schema gives it. order has the local names of the child elements
// of n in the order of the schema. c goes before the first child that the
// order puts after it. Children that are not in order (an extension, for
// example) do not move.
func (n *xmlNode) insertOrdered(c *xmlNode, order []string) {
	rank := func(local string) int {
		for i, name := range order {
			if name == local {
				return i
			}
		}
		return -1
	}
	own := rank(c.local)
	if own >= 0 {
		for i, x := range n.children {
			if x.kind == xmlElement && rank(x.local) > own {
				n.insert(i, c)
				return
			}
		}
	}
	// At the end, but before white space that is before the end tag.
	end := len(n.children)
	for end > 0 && n.children[end-1].kind == xmlText && strings.TrimSpace(n.children[end-1].value) == "" {
		end--
	}
	n.insert(end, c)
}

// clone returns a copy of n and of all nodes below it, with no parent.
func (n *xmlNode) clone() *xmlNode {
	out := &xmlNode{
		kind:   n.kind,
		prefix: n.prefix,
		local:  n.local,
		value:  n.value,
		raw:    n.raw,
		rawEnd: n.rawEnd,
	}
	if len(n.attrs) > 0 {
		out.attrs = append([]xmlAttr(nil), n.attrs...)
	}
	if len(n.children) > 0 {
		out.children = make([]*xmlNode, len(n.children))
		for i, c := range n.children {
			cc := c.clone()
			cc.parent = out
			out.children[i] = cc
		}
	}
	return out
}

// renamePrefixes changes the prefixes of the elements of a new fragment to
// the prefixes that the part has for the same namespaces. from and to have
// the same length.
func (n *xmlNode) renamePrefixes(from, to []string) {
	if n.kind != xmlElement {
		return
	}
	for i, p := range from {
		if n.prefix == p && to[i] != p {
			n.prefix = to[i]
			n.touch()
			break
		}
	}
	for _, c := range n.children {
		c.renamePrefixes(from, to)
	}
}
