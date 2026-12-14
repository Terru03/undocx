package wml

import (
	"encoding/xml"
	"io"
	"strings"

	"github.com/gomcpgo/undocx/internal/xmlstream"
)

const (
	nsChart   = "http://schemas.openxmlformats.org/drawingml/2006/chart"
	nsDrawing = "http://schemas.openxmlformats.org/drawingml/2006/main"
)

// maxChartTitle bounds the text of a chart's title that is read, in bytes.
const maxChartTitle = 1024

// ReadChartTitle reads a chart part (c:chartSpace) from x, which must be at
// its start, and returns the title the chart shows: the text of c:title in
// c:chart, typed (a:t) or taken from a cell (c:v). It is empty when the chart
// has none. The titles of axes are not the chart's. On an error it returns
// what was read before it.
func ReadChartTitle(x *xmlstream.Reader) (string, error) {
	var sb strings.Builder
	// The depths of c:chart and of its c:title once they are open.
	chart, title := 0, 0
	for {
		tok, err := x.Token()
		if err == io.EOF {
			return strings.TrimSpace(sb.String()), nil
		}
		if err != nil {
			return strings.TrimSpace(sb.String()), err
		}
		switch el := tok.(type) {
		case xml.EndElement:
			d := x.Depth()
			if title > d {
				// One title is enough.
				return strings.TrimSpace(sb.String()), nil
			}
			if chart > d {
				return "", nil
			}
		case xml.StartElement:
			d := x.Depth()
			switch {
			case d == 2 && el.Name.Space == nsChart && el.Name.Local == "chart":
				chart = d
			case chart > 0 && d == chart+1 && el.Name.Space == nsChart && el.Name.Local == "title":
				title = d
			case title > 0 && el.Name.Space == nsDrawing && el.Name.Local == "p" && sb.Len() > 0:
				sb.WriteByte(' ')
			case title > 0 && (el.Name.Space == nsDrawing && el.Name.Local == "t" || el.Name.Space == nsChart && el.Name.Local == "v"):
				s, err := charData(x)
				if sb.Len() < maxChartTitle {
					sb.WriteString(s)
				}
				if err != nil {
					return strings.TrimSpace(sb.String()), err
				}
			case chart > 0 && d == chart+1:
				// The plot area, the legend: nothing of the title.
				if err := x.Skip(); err != nil {
					return "", unexpectedEOF(err)
				}
			}
		}
	}
}

// charData returns the text of the element whose start tag was read last.
func charData(x *xmlstream.Reader) (string, error) {
	var sb strings.Builder
	depth := x.Depth()
	for {
		tok, err := x.Token()
		if err != nil {
			return sb.String(), unexpectedEOF(err)
		}
		switch t := tok.(type) {
		case xml.CharData:
			if sb.Len() < maxChartTitle {
				sb.Write(t)
			}
		case xml.EndElement:
			if x.Depth() < depth {
				return sb.String(), nil
			}
		}
	}
}
