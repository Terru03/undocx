package body

import (
	"errors"
	"strings"
	"unicode"

	"github.com/gomcpgo/undocx/internal/diag"
	"github.com/gomcpgo/undocx/internal/model"
	"github.com/gomcpgo/undocx/internal/wml"
)

// WarnMargins: a header or a footer could not be read in full.
const WarnMargins = "headers-footers"

// margins is what the reader keeps about headers and footers.
//
// A header is handed on where its section starts and a footer where its
// section ends, in the first section that shows it. Only those Word shows
// count: the first-page one where the section has a title page, the
// even-page one where the document has even and odd headers, and the default
// one. A section without a reference of a kind takes the previous section's,
// and a header with the same text as one handed on before is not handed on
// again. Each part is read once, the first time it is needed.
type margins struct {
	// refs is the references in force, headers and then footers, by kind:
	// those of section at, or of the last section before it that had one of
	// the kind.
	refs [2][3]string
	at   int
	// headed counts the sections whose headers have been handed on.
	headed int
	// parts is the headers and footers read, by relationship ID.
	parts map[string]*marginPart
	// seen is the text of the headers and the footers handed on.
	seen map[string]bool
	// lists counts the numbered paragraphs of headers and footers, which
	// Word counts apart from the text: all the headers and footers are one
	// sequence.
	lists *lists
}

func newMargins(w *walker) *margins {
	return &margins{at: -1, parts: map[string]*marginPart{}, seen: map[string]bool{}, lists: newLists(w.cfg.Numbering, w.cfg.Styles)}
}

// headers hands on the headers of the section being read, before its first
// block, if that has not been done.
func (w *walker) headers() bool {
	m := w.margins
	if m == nil || m.headed > w.notes.section {
		return true
	}
	m.headed = w.notes.section + 1
	return w.marginsOf(model.HeaderStory, w.notes.section)
}

// footers hands on the footers of the section being read, after its last
// block. Its headers go first, for a section that has no block.
func (w *walker) footers() bool {
	if w.margins == nil {
		return true
	}
	return w.headers() && w.marginsOf(model.FooterStory, w.notes.section)
}

// marginsOf hands on the headers or the footers of section i that Word
// shows and that have not been handed on.
func (w *walker) marginsOf(story model.Story, i int) bool {
	m := w.margins
	sec, err := w.sectionAt(i)
	if err != nil {
		// The context ended or a limit was met; the reading of the text meets
		// it too and reports it.
		return true
	}
	for m.at < i {
		m.at++
		s := sec
		if m.at != i {
			if s, err = w.sectionAt(m.at); err != nil {
				return true
			}
		}
		for k := range 3 {
			if s.Headers[k] != "" {
				m.refs[0][k] = s.Headers[k]
			}
			if s.Footers[k] != "" {
				m.refs[1][k] = s.Footers[k]
			}
		}
	}
	refs := m.refs[0]
	if story == model.FooterStory {
		refs = m.refs[1]
	}
	kinds := make([]int, 0, 3)
	if sec.TitlePage {
		kinds = append(kinds, wml.MarginFirst)
	}
	kinds = append(kinds, wml.MarginDefault)
	if w.cfg.EvenAndOdd {
		kinds = append(kinds, wml.MarginEven)
	}
	for _, k := range kinds {
		id := refs[k]
		if id == "" {
			continue
		}
		part := w.marginPart(id)
		key := story.String() + "\x00" + part.text
		// One with nothing but a page number, now left out, says nothing.
		if m.seen[key] || !strings.ContainsFunc(part.text, func(r rune) bool { return unicode.IsLetter(r) || unicode.IsDigit(r) }) {
			continue
		}
		m.seen[key] = true
		for _, b := range part.blocks {
			b.Story = story
			b.Path = w.path
			w.blocks++
			if !w.yield(b) {
				return false
			}
		}
	}
	return true
}

// marginText returns the text of a header or a footer, to tell whether two
// are the same.
func marginText(blocks []model.Block) string {
	var sb strings.Builder
	for _, b := range blocks {
		sb.WriteString(strings.Join(strings.Fields(b.Text()), " "))
		sb.WriteByte('\n')
	}
	return sb.String()
}

// marginPart is a header or a footer: its blocks, and its text, by which
// two are the same.
type marginPart struct {
	blocks []model.Block
	text   string
}

// marginPart returns the header or the footer with the given relationship
// ID, reading it the first time it is asked for. The results of the fields
// that number pages are left out of it.
func (w *walker) marginPart(id string) *marginPart {
	m := w.margins
	if mp, ok := m.parts[id]; ok {
		return mp
	}
	mp := &marginPart{}
	m.parts[id] = mp
	part, err := w.cfg.OpenMargin(id)
	if err != nil || part == nil {
		// An error here is the context or a limit, which the reading of the
		// text meets too.
		return mp
	}
	if part.Close != nil {
		defer part.Close()
	}
	cfg := w.cfg
	cfg.Links, cfg.Charts = part.Links, part.Charts
	cfg.OpenNotes, cfg.OpenComments, cfg.OpenMargin = nil, nil, nil
	cfg.Breaks, cfg.pageFields = false, true
	child := newWalker(part.X, cfg)
	// A heading in a header is not a section of the document.
	child.box = 1
	child.lists = m.lists
	var blocks []model.Block
	child.yield = func(b model.Block) bool {
		blocks = append(blocks, b)
		return true
	}
	child.out = child.yield
	err = child.readBlocks(0)
	child.flushCarry()
	w.lists.take(child.lists)
	w.merge(child)
	if err != nil && errors.Is(err, diag.ErrDamaged) {
		w.cfg.Log.Add(WarnMargins, "a header or a footer is damaged, and what follows the damage was not read: %v", err)
	}
	mp.blocks, mp.text = blocks, marginText(blocks)
	return mp
}
