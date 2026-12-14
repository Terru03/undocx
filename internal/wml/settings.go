package wml

import (
	"encoding/xml"
	"io"

	"github.com/gomcpgo/undocx/internal/xmlstream"
)

// ReadEvenAndOdd reads the settings part from x for w:evenAndOddHeaders:
// whether even pages have headers and footers of their own. Without it
// Word does not use the even-page headers and footers that sections refer
// to. On an error it returns what was read before it.
func ReadEvenAndOdd(x *xmlstream.Reader) (bool, error) {
	on := false
	for {
		tok, err := x.Token()
		if err == io.EOF {
			return on, nil
		}
		if err != nil {
			return on, err
		}
		el, ok := tok.(xml.StartElement)
		if !ok || x.Depth() < 2 {
			continue
		}
		if el.Name.Space == NS && el.Name.Local == "evenAndOddHeaders" {
			on = Bool(el) == On
		}
		if err := x.Skip(); err != nil {
			return on, unexpectedEOF(err)
		}
	}
}

// SettingsAttrs reports the elements whose attributes ReadEvenAndOdd reads,
// for a quick reader (xmlstream.Options.Quick).
func SettingsAttrs(n xml.Name) bool {
	return n.Local == "evenAndOddHeaders"
}
