package body

import (
	"encoding/xml"
	"io"
	"strings"

	"github.com/gomcpgo/undocx/internal/diag"
	"github.com/gomcpgo/undocx/internal/model"
	"github.com/gomcpgo/undocx/internal/wml"
	"github.com/gomcpgo/undocx/internal/xmlstream"
)

// Namespaces of DrawingML.
const (
	nsWP       = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
	nsDrawing  = "http://schemas.openxmlformats.org/drawingml/2006/main"
	nsChart    = "http://schemas.openxmlformats.org/drawingml/2006/chart"
	uriDiagram = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
)

// object adds an embedded or linked object to the paragraph, when the run
// that holds it is shown.
func (w *walker) object(p *para, obj wml.Object) {
	if !w.shown(p) || p.custom != nil {
		return
	}
	name, equation := objectName(obj.ProgID)
	data := &model.ObjectData{
		Name:     name,
		ProgID:   strings.ToValidUTF8(obj.ProgID, ""),
		Title:    strings.Join(strings.Fields(strings.ToValidUTF8(obj.Title, "")), " "),
		Equation: equation,
		Linked:   obj.Linked,
	}
	if len(data.ProgID) > maxProgID {
		data.ProgID = data.ProgID[:maxProgID]
	}
	if r := []rune(data.Title); len(r) > maxObjectTitle {
		data.Title = string(r[:maxObjectTitle]) + "…"
	}
	w.feed(" ")
	p.inlines = append(p.inlines, model.Inline{Kind: model.Object, Object: data, Commented: w.commented(), Change: w.change(p)})
}

const (
	maxProgID      = 128
	maxObjectTitle = 200
)

// graphic handles a:graphicData, the content of a drawing. A chart or a
// SmartArt diagram is named where it stands, as an embedded object is, and
// its content is not read. Anything else is read on into, since a text box
// holds paragraphs.
func (w *walker) graphic(p *para, el xml.StartElement) error {
	uri, _ := xmlstream.Transitional(strings.TrimSpace(wml.Attr(el, "uri")))
	switch uri {
	case nsChart:
		id, err := w.chartID()
		title := ""
		if part := w.cfg.Charts[id]; part != "" && w.cfg.ChartTitle != nil && w.shown(p) && p.custom == nil {
			title = w.cfg.ChartTitle(part)
		}
		if strings.TrimSpace(title) == "" {
			title = p.drawTitle
		}
		w.drawing(p, "chart", title)
		return err
	case uriDiagram:
		w.drawing(p, "SmartArt diagram", p.drawTitle)
		return w.x.Skip()
	}
	return nil
}

// chartID reads the content of a drawing that is a chart, and returns the
// relationship ID of the chart's part (c:chart r:id).
func (w *walker) chartID() (string, error) {
	depth := w.x.Depth()
	id := ""
	for {
		tok, err := w.x.Token()
		if err != nil {
			if err == io.EOF {
				err = diag.Damaged("the document ends inside a chart")
			}
			return id, err
		}
		switch el := tok.(type) {
		case xml.EndElement:
			if w.x.Depth() < depth {
				return id, nil
			}
		case xml.StartElement:
			if el.Name.Space == nsChart && el.Name.Local == "chart" && id == "" {
				for _, a := range el.Attr {
					if a.Name.Local == "id" && a.Name.Space != "" {
						id = a.Value
					}
				}
			}
		}
	}
}

// drawing adds a chart or a SmartArt diagram to the paragraph, when the run
// that holds it is shown. One that floats is a paragraph of its own after
// the paragraph it is anchored in, as a text box is: where in the text its
// anchor falls is not where it is, and may be inside a word.
func (w *walker) drawing(p *para, name, title string) {
	if !w.shown(p) || p.custom != nil {
		return
	}
	title = strings.Join(strings.Fields(strings.ToValidUTF8(title, "")), " ")
	if r := []rune(title); len(r) > maxObjectTitle {
		title = string(r[:maxObjectTitle]) + "…"
	}
	in := model.Inline{Kind: model.Object, Object: &model.ObjectData{Name: name, Title: title, Drawing: true}, Change: w.change(p)}
	if p.floating {
		p.after = append(p.after, model.Block{Inlines: []model.Inline{in}})
		return
	}
	w.feed(" ")
	in.Commented = w.commented()
	p.inlines = append(p.inlines, in)
}

// objectKinds names the kinds of object found in Word documents, by their
// ProgID without the version at its end, in lower case.
var objectKinds = map[string]string{
	"excel.sheet":                   "Excel worksheet",
	"excel.sheetmacroenabled":       "Excel worksheet",
	"excel.sheetbinarymacroenabled": "Excel worksheet",
	"excel.chart":                   "Excel chart",
	"excel.template":                "Excel template",
	"word.document":                 "Word document",
	"word.documentmacroenabled":     "Word document",
	"word.template":                 "Word template",
	"word.picture":                  "Word picture",
	"powerpoint.show":               "PowerPoint presentation",
	"powerpoint.showmacroenabled":   "PowerPoint presentation",
	"powerpoint.slide":              "PowerPoint slide",
	"powerpoint.slidemacroenabled":  "PowerPoint slide",
	"visio.drawing":                 "Visio drawing",
	"msproject.project":             "Project plan",
	"acroexch.document":             "PDF document",
	"acrobat.document":              "PDF document",
	"acroexch.document.dc":          "PDF document",
	"package":                       "file",
	"pbrush":                        "Paint picture",
	"paint.picture":                 "Paint picture",
	"msgraph.chart":                 "chart",
	"opendocument.calcdocument":     "spreadsheet",
	"opendocument.writerdocument":   "text document",
	"opendocument.impressdocument":  "presentation",
	"opendocument.drawdocument":     "drawing",
	"opendocument.chartdocument":    "chart",
	"wordpad.document":              "WordPad document",
	"packager.shell":                "file",
}

// objectName returns what an object is, in words, from its ProgID, and
// whether it is an equation. A ProgID that is not known is its own name,
// cut to the characters a ProgID is made of.
func objectName(progID string) (string, bool) {
	id := strings.ToLower(strings.TrimSpace(progID))
	switch {
	case strings.HasPrefix(id, "equation.dsmt"), strings.HasPrefix(id, "mathtype"):
		return "equation (MathType)", true
	case id == "equation" || strings.HasPrefix(id, "equation."):
		return "equation (Equation Editor)", true
	case strings.HasPrefix(id, "opendocument.mathdocument"):
		return "equation (LibreOffice Math)", true
	}
	// The version at the end: Excel.Sheet.12, Visio.Drawing.11.
	base := id
	for {
		i := strings.LastIndexByte(base, '.')
		if i < 0 || strings.Trim(base[i+1:], "0123456789") != "" {
			break
		}
		base = base[:i]
	}
	if name, ok := objectKinds[base]; ok {
		return name, false
	}
	name := strings.Map(func(r rune) rune {
		switch {
		case r >= 'a' && r <= 'z', r >= 'A' && r <= 'Z', r >= '0' && r <= '9', r == '.', r == '_':
			return r
		}
		return -1
	}, progID)
	if len(name) > 64 {
		name = name[:64]
	}
	if name == "" {
		return "object", false
	}
	return "object (" + name + ")", false
}
