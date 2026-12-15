package undocx_test

import (
	"strings"
	"testing"
	"time"

	"github.com/gomcpgo/undocx"
	"github.com/gomcpgo/undocx/internal/docxtest"
)

func hdrRef(kind, id string) string {
	return `<w:headerReference w:type="` + kind + `" r:id="` + id + `"/>`
}

func ftrRef(kind, id string) string {
	return `<w:footerReference w:type="` + kind + `" r:id="` + id + `"/>`
}

// sectEnd is the last paragraph of a section, with the section's
// properties: its references to headers and footers, then anything else.
func sectEnd(refs, extra, text string) string {
	return ppr(`<w:sectPr>`+refs+extra+`</w:sectPr>`, r(text))
}

// TestHeadersFooters states the rules for headers and footers. Which ones
// Word shows on which page was checked in Word, with documents built as these
// are.
func TestHeadersFooters(t *testing.T) {
	type build func(d *docxtest.Doc) *docxtest.Doc
	cases := []struct {
		name     string
		doc      build
		opts     undocx.ReadOptions
		md, text string
	}{
		{
			"a section without a reference of a kind shows the previous section's",
			func(d *docxtest.Doc) *docxtest.Doc {
				h1, f1, h3 := d.Header(p("Header A")), d.Footer(p("Footer A")), d.Header(p("Header C"))
				return d.Body(p("S1 one"), sectEnd(hdrRef("default", h1)+ftrRef("default", f1), "", "S1 two"),
					p("S2 one"), sectEnd("", "", "S2 two"), p("S3")).
					SectPr(`<w:sectPr>` + hdrRef("default", h3) + `</w:sectPr>`)
			},
			undocx.ReadOptions{},
			"<!-- header -->\nHeader A\n\nS1 one\n\nS1 two\n\n<!-- footer -->\nFooter A\n\nS2 one\n\nS2 two\n\n<!-- header -->\nHeader C\n\nS3\n",
			"[header]\nHeader A\nS1 one\nS1 two\n[footer]\nFooter A\nS2 one\nS2 two\n[header]\nHeader C\nS3\n",
		},
		{
			"a first-page header counts where the section has a title page; one is inherited, and none is none",
			func(d *docxtest.Doc) *docxtest.Doc {
				d1 := d.Header(p("Default 1"))
				f2, d2 := d.Header(p("First 2")), d.Header(p("Default 2"))
				f4 := d.Header(p("First 4, no title page"))
				return d.Body(sectEnd(hdrRef("default", d1), `<w:titlePg/>`, "S1"),
					sectEnd(hdrRef("first", f2)+hdrRef("default", d2), `<w:titlePg/>`, "S2"),
					sectEnd("", `<w:titlePg/>`, "S3"),
					p("S4")).SectPr(`<w:sectPr>` + hdrRef("first", f4) + `<w:titlePg w:val="0"/></w:sectPr>`)
			},
			undocx.ReadOptions{},
			"<!-- header -->\nDefault 1\n\nS1\n\n<!-- header -->\nFirst 2\n\nDefault 2\n\nS2\n\nS3\n\nS4\n",
			"[header]\nDefault 1\nS1\n[header]\nFirst 2\nDefault 2\nS2\nS3\nS4\n",
		},
		{
			"an even-page header counts only where the settings ask for them",
			func(d *docxtest.Doc) *docxtest.Doc {
				o, e := d.Header(p("Odd")), d.Header(p("Even"))
				return d.Body(p("Body")).SectPr(`<w:sectPr>` + hdrRef("default", o) + hdrRef("even", e) + `</w:sectPr>`)
			},
			undocx.ReadOptions{},
			"<!-- header -->\nOdd\n\nBody\n", "[header]\nOdd\nBody\n",
		},
		{
			"and the settings may say no",
			func(d *docxtest.Doc) *docxtest.Doc {
				o, e := d.Header(p("Odd")), d.Header(p("Even"))
				return d.Settings(`<w:evenAndOddHeaders w:val="0"/>`).Body(p("Body")).SectPr(`<w:sectPr>` + hdrRef("default", o) + hdrRef("even", e) + `</w:sectPr>`)
			},
			undocx.ReadOptions{},
			"<!-- header -->\nOdd\n\nBody\n", "[header]\nOdd\nBody\n",
		},
		{
			"with even and odd headers, a section without an even one shows the previous section's",
			func(d *docxtest.Doc) *docxtest.Doc {
				o1, e1, o2 := d.Header(p("Odd 1")), d.Header(p("Even 1")), d.Header(p("Odd 2"))
				return d.Settings(`<w:evenAndOddHeaders/>`).Body(sectEnd(hdrRef("default", o1)+hdrRef("even", e1), "", "S1"), p("S2")).
					SectPr(`<w:sectPr>` + hdrRef("default", o2) + `</w:sectPr>`)
			},
			undocx.ReadOptions{},
			"<!-- header -->\nOdd 1\n\nEven 1\n\nS1\n\n<!-- header -->\nOdd 2\n\nS2\n",
			"[header]\nOdd 1\nEven 1\nS1\n[header]\nOdd 2\nS2\n",
		},
		{
			"two with the same text are written once",
			func(d *docxtest.Doc) *docxtest.Doc {
				f, h := d.Header(p("Acme Ltd")), d.Header(para(r("Acme "), docxtest.Field("PAGE", r("2")), r("Ltd")))
				return d.Body(p("Body")).SectPr(`<w:sectPr>` + hdrRef("first", f) + hdrRef("default", h) + `<w:titlePg/></w:sectPr>`)
			},
			undocx.ReadOptions{},
			"<!-- header -->\nAcme Ltd\n\nBody\n", "[header]\nAcme Ltd\nBody\n",
		},
		{
			"the numbers of pages are left out, and a footer of nothing else is not written; the paragraphs of one that has more are",
			func(d *docxtest.Doc) *docxtest.Doc {
				f1 := d.Footer(para(r("Page "), docxtest.Field(" PAGE \\* MERGEFORMAT ", r("3")), r(" of "), `<w:fldSimple w:instr=" NUMPAGES ">`+r("12")+`</w:fldSimple>`))
				f2 := d.Footer(para(r("- "), docxtest.Field("PAGE", r("4")), r(" -")) + para(r("Printed on page "), docxtest.Field("PAGE", r("4")), r(", in draft.")))
				f3 := d.Footer(para(r("Chapter "), docxtest.Field(`STYLEREF "heading 1"`, r("Scope")), r(" "), `<w:r><w:tab/></w:r>`, r("section "), docxtest.Field("SECTIONPAGES", r("2"))))
				return d.Body(sectEnd(ftrRef("default", f1), "", "S1"), sectEnd(ftrRef("default", f2), "", "S2"), p("S3")).
					SectPr(`<w:sectPr>` + ftrRef("default", f3) + `</w:sectPr>`)
			},
			undocx.ReadOptions{},
			"S1\n\n<!-- footer -->\nPage of\n\nS2\n\n<!-- footer -->\n\\- -\n\nPrinted on page, in draft.\n\nS3\n\n<!-- footer -->\nChapter \tsection\n",
			"S1\n[footer]\nPage of\nS2\n[footer]\n- -\nPrinted on page, in draft.\nS3\n[footer]\nChapter \tsection\n",
		},
		{
			"numbered paragraphs of headers and footers are counted apart from the text's",
			func(d *docxtest.Doc) *docxtest.Doc {
				h, f := d.Header(pnum(1, 0, "Header item")), d.Footer(pnum(1, 0, "Footer item"))
				return d.Numbering(abs(0, lvl(0, 1, "decimal", "%1.", ""))+num(1, 0, "")).
					Body(pnum(1, 0, "Body one"), pnum(1, 0, "Body two")).
					SectPr(`<w:sectPr>` + hdrRef("default", h) + ftrRef("default", f) + `</w:sectPr>`)
			},
			undocx.ReadOptions{},
			"<!-- header -->\n1. Header item\n\n1. Body one\n2. Body two\n\n<!-- footer -->\n2. Footer item\n",
			"[header]\n1. Header item\n1. Body one\n2. Body two\n[footer]\n2. Footer item\n",
		},
		{
			"with breaks, a header follows the break that starts its section",
			func(d *docxtest.Doc) *docxtest.Doc {
				h1, f1, h2 := d.Header(p("Header 1")), d.Footer(p("Footer 1")), d.Header(p("Header 2"))
				return d.Body(ppr(`<w:sectPr>`+hdrRef("default", h1)+ftrRef("default", f1)+`</w:sectPr>`, r("A"), page), p("B")).
					SectPr(`<w:sectPr>` + hdrRef("default", h2) + `</w:sectPr>`)
			},
			undocx.ReadOptions{Breaks: true},
			"<!-- header -->\nHeader 1\n\nA\n\n<!-- footer -->\nFooter 1\n\n<!-- section break (next page) -->\n\n<!-- header -->\nHeader 2\n\nB\n",
			"[header]\nHeader 1\nA\n[footer]\nFooter 1\n\f\n[header]\nHeader 2\nB\n",
		},
		{
			"tracked changes in a header are read as in the text",
			func(d *docxtest.Doc) *docxtest.Doc {
				h := d.Header(para(r("Draft "), `<w:del w:id="1"`+byAnn+`><w:r><w:delText>OLD</w:delText></w:r></w:del>`, `<w:ins w:id="2"`+byAnn+`>`+r("new")+`</w:ins>`))
				return d.Body(p("Body")).SectPr(`<w:sectPr>` + hdrRef("default", h) + `</w:sectPr>`)
			},
			undocx.ReadOptions{TrackedChanges: undocx.ShowMarkup},
			"<!-- header -->\nDraft {~~OLD~>new~~}{>>Ann Lee, 2026-01-05<<}\n\nBody\n",
			"[header]\nDraft {~~OLD~>new~~}{>>Ann Lee, 2026-01-05<<}\nBody\n",
		},
		{
			"a reference to a part that is not there, and a header with no text",
			func(d *docxtest.Doc) *docxtest.Doc {
				h := d.Header(p(" "))
				return d.Body(p("Body")).SectPr(`<w:sectPr>` + hdrRef("default", "rIdNone") + hdrRef("first", h) + `<w:titlePg/></w:sectPr>`)
			},
			undocx.ReadOptions{},
			"Body\n", "Body\n",
		},
	}
	for _, c := range cases {
		t.Run(c.name, func(t *testing.T) {
			opts := c.opts
			opts.HeadersFooters = true
			md, text := both(t, c.doc(docxtest.New()), opts)
			if md != c.md {
				t.Errorf("Markdown\n%q\nwant\n%q", md, c.md)
			}
			if text != c.text {
				t.Errorf("text\n%q\nwant\n%q", text, c.text)
			}
			// Off, which is the default, none of them is read.
			opts.HeadersFooters = false
			md, _ = both(t, c.doc(docxtest.New()), opts)
			if strings.Contains(md, "<!-- header") || strings.Contains(md, "<!-- footer") {
				t.Errorf("without HeadersFooters:\n%s", md)
			}
		})
	}
}

func TestHeadersFootersFixture(t *testing.T) {
	md, _ := both(t, fixture(t, "headers-footers"), undocx.ReadOptions{HeadersFooters: true})
	want := "<!-- header -->\nHEADERTEXT Acme confidential\n\nBody paragraph.\n\n<!-- footer -->\nFOOTERTEXT page\n"
	if md != want {
		t.Errorf("Markdown\n%q\nwant\n%q", md, want)
	}
}

// The blocks of headers and footers say where they are, stand where they
// are written in the headings of the text, and open no section of their own.
func TestHeaderBlocks(t *testing.T) {
	d := docxtest.New().Styles(docxtest.NormalStyle + style("H1", "heading 1", "", "", ""))
	h1 := d.Header(docxtest.PStyle("H1", "Report") + p("Second line"))
	h2 := d.Header(p("Part two"))
	d.Body(docxtest.PStyle("H1", "Intro"), sectEnd(hdrRef("default", h1), "", "First."), p("Second.")).
		SectPr(`<w:sectPr>` + hdrRef("default", h2) + `</w:sectPr>`)
	doc := mustOpen(t, d.Bytes())
	type got struct {
		kind  undocx.BlockKind
		story undocx.Story
		path  string
		text  string
	}
	var blocks []got
	for b, err := range doc.Blocks(ctx, undocx.ReadOptions{HeadersFooters: true}) {
		if err != nil {
			t.Fatal(err)
		}
		blocks = append(blocks, got{b.Kind, b.Story, strings.Join(b.Path, "/"), strings.TrimSpace(b.Text())})
	}
	want := []got{
		{undocx.Paragraph, undocx.HeaderStory, "", "[header]\nReport"},
		{undocx.Paragraph, undocx.HeaderStory, "", "[header]\nSecond line"},
		{undocx.Heading, undocx.MainStory, "", "Intro"},
		{undocx.Paragraph, undocx.MainStory, "Intro", "First."},
		{undocx.Paragraph, undocx.HeaderStory, "Intro", "[header]\nPart two"},
		{undocx.Paragraph, undocx.MainStory, "Intro", "Second."},
	}
	if len(blocks) != len(want) {
		t.Fatalf("blocks\n%+v\nwant\n%+v", blocks, want)
	}
	for i := range want {
		if blocks[i] != want[i] {
			t.Errorf("block %d is %+v, want %+v", i, blocks[i], want[i])
		}
	}
}

// OmitNotes leaves out the notes and the marks that refer to them, typed
// marks included.
func TestOmitNotes(t *testing.T) {
	d := docxtest.New().
		Footnotes(fn(1, "Before tax.") + fnOf(2, `<w:p>`+r("* Estimated.")+`</w:p>`)).
		Endnotes(en(1, "Source.")).
		Body(para(r("Rates rise"), fnRef(1), r(" each year"), `<w:r><w:footnoteReference w:customMarkFollows="1" w:id="2"/><w:t>*</w:t></w:r>`, r("."), enRef(1)))
	md, text := both(t, d, undocx.ReadOptions{OmitNotes: true})
	if md != "Rates rise each year.\n" || text != "Rates rise each year.\n" {
		t.Errorf("Markdown %q, text %q", md, text)
	}
	md, _ = both(t, d, undocx.ReadOptions{})
	if !strings.Contains(md, "[^*]: Estimated.") || !strings.Contains(md, "Before tax.") {
		t.Errorf("with notes:\n%s", md)
	}
}

func TestCharts(t *testing.T) {
	cases := []struct {
		name     string
		doc      func() *docxtest.Doc
		md, text string
	}{
		{
			"a title taken from a cell",
			func() *docxtest.Doc {
				d := docxtest.New()
				c := d.Chart(docxtest.BarChart(`<c:title><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Revenue</c:v></c:pt></c:strCache></c:strRef></c:tx><c:overlay val="0"/></c:title>`))
				return d.Body(para(d.ChartRun(1, c, "")))
			},
			"<!-- chart: Revenue -->\n", "[chart: Revenue]\n",
		},
		{
			"a title of two lines",
			func() *docxtest.Doc {
				d := docxtest.New()
				c := d.Chart(docxtest.BarChart(`<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Sales</a:t></a:r></a:p><a:p><a:r><a:t>2026 -- first half</a:t></a:r></a:p></c:rich></c:tx></c:title>`))
				return d.Body(para(r("See "), d.ChartRun(1, c, "")))
			},
			"See <!-- chart: Sales 2026 - first half -->\n", "See [chart: Sales 2026 -- first half]\n",
		},
		{
			"a chart whose part is missing has the drawing's title",
			func() *docxtest.Doc {
				d := docxtest.New()
				return d.Body(para(d.ChartRun(1, "rIdNone", "Headcount")))
			},
			"<!-- chart: Headcount -->\n", "[chart: Headcount]\n",
		},
		{
			"a chart in hidden text, and one in deleted text, are not there",
			func() *docxtest.Doc {
				d := docxtest.New()
				c := d.Chart(docxtest.BarChart(docxtest.ChartTitle("HIDDEN")))
				hidden := strings.Replace(d.ChartRun(1, c, ""), "<w:r>", `<w:r><w:rPr><w:vanish/></w:rPr>`, 1)
				return d.Body(para(r("A"), hidden, `<w:del w:id="1"`+byAnn+`>`+d.SmartArt(2, "DELETED")+`</w:del>`, r("B")))
			},
			"AB\n", "AB\n",
		},
		{
			"a chart that floats follows the paragraph it is anchored in",
			func() *docxtest.Doc {
				d := docxtest.New()
				c := d.Chart(docxtest.BarChart(docxtest.ChartTitle("Floating")))
				floating := strings.ReplaceAll(d.ChartRun(1, c, ""), "wp:inline", "wp:anchor")
				return d.Body(para(r("Anch"), floating, r("ored here.")), p("Next."))
			},
			"Anchored here.\n\n<!-- chart: Floating -->\n\nNext.\n", "Anchored here.\n[chart: Floating]\nNext.\n",
		},
		{
			"Strict",
			func() *docxtest.Doc {
				d := docxtest.New().Strict()
				c := d.Chart(docxtest.BarChart(docxtest.ChartTitle("Strict chart")))
				return d.Body(para(d.ChartRun(1, c, "")), para(d.SmartArt(2, "")))
			},
			"<!-- chart: Strict chart -->\n\n<!-- SmartArt diagram -->\n", "[chart: Strict chart]\n[SmartArt diagram]\n",
		},
	}
	for _, c := range cases {
		t.Run(c.name, func(t *testing.T) {
			md, text := both(t, c.doc(), undocx.ReadOptions{})
			if md != c.md {
				t.Errorf("Markdown\n%q\nwant\n%q", md, c.md)
			}
			if text != c.text {
				t.Errorf("text\n%q\nwant\n%q", text, c.text)
			}
		})
	}
	// The block holds the chart as an object of its own.
	doc := mustOpen(t, fixture(t, "charts").Bytes())
	for b, err := range doc.Blocks(ctx, undocx.ReadOptions{}) {
		if err != nil {
			t.Fatal(err)
		}
		for _, in := range b.Inlines {
			if in.Kind == undocx.Object && (!in.Object.Drawing || in.Object.ProgID != "") {
				t.Errorf("object %+v", in.Object)
			}
		}
	}
}

// FuzzMargins reads arbitrary bytes as the main part, a header and a footer.
// Whatever they hold, reading the headers and footers must leave the blocks
// of the text as they are without them.
func FuzzMargins(f *testing.F) {
	d := docxtest.New().Settings(`<w:evenAndOddHeaders/>`).Numbering(abs(0, lvl(0, 1, "decimal", "%1.", "")) + num(1, 0, ""))
	h := d.Header(p("Header") + pnum(1, 0, "Item"))
	ft := d.Footer(para(r("Page "), docxtest.Field("PAGE", r("1"))))
	d.Body(sectEnd(hdrRef("default", h)+hdrRef("even", h)+ftrRef("first", ft), `<w:titlePg/>`, "S1"), pnum(1, 0, "Body")).
		SectPr(`<w:sectPr>` + ftrRef("default", ft) + `</w:sectPr>`)
	entries := d.Entries()
	find := func(suffix string) int {
		for i, e := range entries {
			if strings.HasSuffix(e.Name, suffix) {
				return i
			}
		}
		f.Fatalf("no part %s", suffix)
		return -1
	}
	main, header, footer := find("document.xml"), find("header1.xml"), find("footer1.xml")
	f.Add(entries[main].Data, entries[header].Data, entries[footer].Data)
	for _, fx := range docxtest.Fixtures() {
		f.Add(entries[main].Data, fx.Doc().Document(), entries[footer].Data)
	}
	f.Fuzz(func(t *testing.T, document, hdr, ftr []byte) {
		e := append([]docxtest.Entry(nil), entries...)
		e[main].Data, e[header].Data, e[footer].Data = document, hdr, ftr
		doc, err := open(docxtest.Zip(e...), undocx.Options{Limits: undocx.Limits{MaxDepth: 64, MaxTokenBytes: 1 << 16, MaxPartBytes: 1 << 20}})
		if err != nil {
			return
		}
		for _, opts := range []undocx.ReadOptions{{}, {Breaks: true, TrackedChanges: undocx.ShowMarkup}} {
			var plain []string
			for b, err := range doc.Blocks(ctx, opts) {
				if err != nil {
					break
				}
				plain = append(plain, b.Text())
			}
			opts.HeadersFooters = true
			var main []string
			for b, err := range doc.Blocks(ctx, opts) {
				if err != nil {
					break
				}
				if b.Story == undocx.MainStory {
					main = append(main, b.Text())
				} else if b.Kind == undocx.NewPage || b.Kind == undocx.Note {
					t.Fatalf("a %v block in a %v", b.Kind, b.Story)
				}
			}
			if strings.Join(plain, "\n") != strings.Join(main, "\n") {
				t.Fatalf("the text changed with headers and footers:\n%q\n%q", plain, main)
			}
		}
	})
}

// TestMarginTime guards the cost of headers and footers: a long header
// shown in every one of many sections, and two that take turns.
func TestMarginTime(t *testing.T) {
	if testing.Short() {
		t.Skip("slow")
	}
	timeIt := func(sections int) time.Duration {
		d := docxtest.New()
		long := d.Header(strings.Repeat(p("A long header line."), 2000))
		a, b := d.Footer(p("Footer A")), d.Footer(p("Footer B"))
		var sb strings.Builder
		for i := range sections {
			f := a
			if i%2 == 1 {
				f = b
			}
			sb.WriteString(sectEnd(hdrRef("default", long)+ftrRef("default", f), "", "Section text."))
		}
		doc := mustOpen(t, d.Body(sb.String()).Bytes())
		start := time.Now()
		md, err := doc.Markdown(ctx, undocx.MarkdownOptions{ReadOptions: undocx.ReadOptions{HeadersFooters: true}})
		if err != nil {
			t.Fatal(err)
		}
		if n := strings.Count(md, "<!-- footer -->"); n != 2 {
			t.Errorf("%d footers written, want 2", n)
		}
		return time.Since(start)
	}
	small, large := timeIt(2000), timeIt(20000)
	if large > 30*small {
		t.Errorf("10 times the sections took %s against %s", large, small)
	}
	t.Logf("2,000 sections: %s; 20,000 sections: %s", small, large)
}
