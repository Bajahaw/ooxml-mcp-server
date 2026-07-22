package ooxml

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"path"
	"strconv"
	"strings"
)

// ValidateOfficeZip validates the internal structure of an Office Open XML document.
func ValidateOfficeZip(data []byte) error {
	return validateOfficeZip(data)
}

func validateOfficeZip(data []byte) error {
	r, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return fmt.Errorf("invalid zip archive: %v", err)
	}

	files := make(map[string]*zip.File)
	for _, f := range r.File {
		files[f.Name] = f
	}

	overrideTypes := make(map[string]string)        // partPath -> ContentType from [Content_Types].xml
	allRelsIDs := make(map[string]map[string]bool)  // relsPath -> set of Relationship Ids
	partRelRefs := make(map[string]map[string]bool) // partPath -> set of r:id values referenced

	xlParts := make(map[string][]byte)

	for _, f := range r.File {
		name := f.Name
		lower := strings.ToLower(name)
		if !strings.HasSuffix(lower, ".xml") && !strings.HasSuffix(lower, ".rels") {
			continue
		}

		rc, err := f.Open()
		if err != nil {
			continue
		}
		content, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			continue
		}

		// 1. Verify XML syntax (detects unclosed tags, malformed XML)
		//    Also collect relationship references (r:id, r:embed, r:link) for forward validation.
		isRelsFile := strings.HasSuffix(lower, ".rels")
		d := xml.NewDecoder(bytes.NewReader(content))
		for {
			tok, err := d.Token()
			if err == io.EOF {
				break
			}
			if err != nil {
				return fmt.Errorf("XML syntax error in '%s': %v", name, err)
			}
			if !isRelsFile {
				if start, ok := tok.(xml.StartElement); ok {
					for _, attr := range start.Attr {
						if attr.Name.Space == relNamespace &&
							(attr.Name.Local == "id" || attr.Name.Local == "embed" || attr.Name.Local == "link") &&
							attr.Value != "" {
							if partRelRefs[name] == nil {
								partRelRefs[name] = make(map[string]bool)
							}
							partRelRefs[name][attr.Value] = true
						}
					}
				}
			}
		}

		// 2. Validate Content Types References
		if name == "[Content_Types].xml" {
			var types struct {
				Defaults []struct {
					Extension string `xml:"Extension,attr"`
				} `xml:"Default"`
				Overrides []struct {
					PartName    string `xml:"PartName,attr"`
					ContentType string `xml:"ContentType,attr"`
				} `xml:"Override"`
			}
			if err := xml.Unmarshal(content, &types); err == nil {
				overridePaths := make(map[string]bool)
				for _, o := range types.Overrides {
					target := strings.TrimPrefix(o.PartName, "/")
					overridePaths[target] = true
					overrideTypes[target] = o.ContentType
					if _, ok := files[target]; !ok {
						return fmt.Errorf("reference error in '%s': PartName '%s' not found inside the document", name, o.PartName)
					}
				}

				defaultExts := make(map[string]bool)
				for _, d := range types.Defaults {
					defaultExts[strings.ToLower(d.Extension)] = true
				}

				for fName, fObj := range files {
					if fName == "[Content_Types].xml" || fObj.FileInfo().IsDir() {
						continue
					}
					// check if this file is either in overrides or has a default extension
					if !overridePaths[fName] {
						ext := strings.ToLower(path.Ext(fName))
						ext = strings.TrimPrefix(ext, ".")
						if !defaultExts[ext] {
							return fmt.Errorf("invalid part name: '%s' is not defined in [Content_Types].xml and has no matching Default extension", fName)
						}
					}
				}
			}
		}

		// 3. Validate XLSX shared string and style index bounds
		if name == "xl/sharedStrings.xml" || name == "xl/styles.xml" ||
			strings.HasPrefix(name, "xl/worksheets/") {
			// collect into a map for cross-validation after all parts are read
			xlParts[name] = content
		}

		// 4. Validate Definitions & Relationships
		if strings.HasSuffix(lower, ".rels") {
			var rels struct {
				Rels []struct {
					Id     string `xml:"Id,attr"`
					Target string `xml:"Target,attr"`
				} `xml:"Relationship"`
			}
			if err := xml.Unmarshal(content, &rels); err == nil {
				ids := make(map[string]bool)
				dir := path.Dir(name)
				baseDir := path.Dir(dir)
				if baseDir == "." {
					baseDir = ""
				} else {
					baseDir += "/"
				}

				for _, r := range rels.Rels {
					ids[r.Id] = true
					if strings.HasPrefix(r.Target, "http://") || strings.HasPrefix(r.Target, "https://") {
						continue
					}
					targetPath := r.Target
					if strings.HasPrefix(targetPath, "/") {
						targetPath = strings.TrimPrefix(targetPath, "/")
					} else {
						targetPath = baseDir + targetPath
					}

					if _, ok := files[targetPath]; !ok {
						clean := strings.ReplaceAll(path.Clean(targetPath), "\\", "/")
						if _, ok2 := files[clean]; !ok2 {
							return fmt.Errorf("reference error in '%s': Target '%s' not found (expected at path '%s')", name, r.Target, targetPath)
						}
					}
				}
				allRelsIDs[name] = ids
			}
		}
	}

	// 5. Cross-validate XLSX cell references against shared strings and styles
	if len(xlParts) > 0 {
		if err := validateXLSXSemantics(xlParts); err != nil {
			return err
		}
	}

	// 6. Verify known OOXML parts have the correct content type registered.
	//    The generic <Default Extension="xml"> is not acceptable for parts that
	//    require a specific content type (charts, drawings, worksheets, etc.).
	for fName := range files {
		expected := expectedContentType(fName)
		if expected == "" {
			continue
		}
		actual, ok := overrideTypes[fName]
		if !ok {
			return fmt.Errorf("content type error: part '%s' has no <Override> in [Content_Types].xml — required ContentType '%s'. Fix: add <Override PartName=\"/%s\" ContentType=\"%s\"/> to [Content_Types].xml. Common types: charts='application/vnd.openxmlformats-officedocument.drawingml.chart+xml', drawings='application/vnd.openxmlformats-officedocument.drawing+xml'", fName, expected, fName, expected)
		}
		if actual != expected {
			return fmt.Errorf("content type error: part '%s' is registered with ContentType '%s' but must be '%s'. Fix: change <Override PartName=\"/%s\" ContentType=\"%s\"/> in [Content_Types].xml", fName, actual, expected, fName, expected)
		}
	}

	// 7. Verify forward relationship references (r:id, r:embed, r:link) resolve.
	//    Every r:id in a part must match a <Relationship Id="..."> in the part's
	//    _rels/<name>.rels file. A missing rels file or unmatched id means Excel
	//    will silently discard the referenced object (chart, drawing, image, etc.).
	for partPath, refs := range partRelRefs {
		relsPath := path.Join(path.Dir(partPath), "_rels", path.Base(partPath)+".rels")
		ids, hasRels := allRelsIDs[relsPath]
		if !hasRels {
			return fmt.Errorf("relationship reference error in '%s': part uses r:id but relationship file '%s' does not exist. Fix: create '%s' with a <Relationship> entry for each referenced id. Example: <Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"/>", partPath, relsPath, relsPath)
		}
		for ref := range refs {
			if !ids[ref] {
				return fmt.Errorf("relationship reference error in '%s': references r:id='%s' which is not defined in '%s'. Fix: add <Relationship Id=\"%s\" Type=\"...\" Target=\"...\"/> to '%s'", partPath, ref, relsPath, ref, relsPath)
			}
		}
	}

	return nil
}

func validateXLSXSemantics(parts map[string][]byte) error {
	// Count shared strings
	sharedStringCount := 0
	if sst, ok := parts["xl/sharedStrings.xml"]; ok {
		var shared struct {
			Count string `xml:"uniqueCount,attr"`
			Items []struct {
			} `xml:"si"`
		}
		if err := xml.Unmarshal(sst, &shared); err == nil {
			sharedStringCount = len(shared.Items)
			// Also check declared count vs actual
			if shared.Count != "" {
				declared, err := strconv.Atoi(shared.Count)
				if err == nil && declared != sharedStringCount {
					return fmt.Errorf("sharedStrings.xml declares uniqueCount=%d but contains %d entries", declared, sharedStringCount)
				}
			}
		}
	}

	// Count cell style entries (cellXfs)
	cellXfCount := 0
	if styles, ok := parts["xl/styles.xml"]; ok {
		var styleSheet struct {
			CellXfs struct {
				Count string `xml:"count,attr"`
				Xfs   []struct {
				} `xml:"xf"`
			} `xml:"cellXfs"`
		}
		if err := xml.Unmarshal(styles, &styleSheet); err == nil {
			cellXfCount = len(styleSheet.CellXfs.Xfs)
			if styleSheet.CellXfs.Count != "" {
				declared, err := strconv.Atoi(styleSheet.CellXfs.Count)
				if err == nil && declared != cellXfCount {
					return fmt.Errorf("styles.xml declares cellXfs count=%d but contains %d entries", declared, cellXfCount)
				}
			}
		}
	}

	// Validate each worksheet
	for name, content := range parts {
		if !strings.HasPrefix(name, "xl/worksheets/") {
			continue
		}

		var sheet struct {
			Data struct {
				Rows []struct {
					R     string `xml:"r,attr"`
					Cells []struct {
						R string `xml:"r,attr"`
						T string `xml:"t,attr"`
						S string `xml:"s,attr"`
						V string `xml:"v"`
					} `xml:"c"`
				} `xml:"row"`
			} `xml:"sheetData"`
		}
		if err := xml.Unmarshal(content, &sheet); err != nil {
			continue
		}

		lastRow := 0
		for _, row := range sheet.Data.Rows {
			// Check row ordering
			if row.R != "" {
				rowNum, err := strconv.Atoi(row.R)
				if err == nil {
					if rowNum <= lastRow {
						return fmt.Errorf("row ordering error in '%s': row %d appears after row %d", name, rowNum, lastRow)
					}
					lastRow = rowNum
				}
			}

			for _, cell := range row.Cells {
				// Check shared string index bounds
				if cell.T == "s" && cell.V != "" {
					idx, err := strconv.Atoi(cell.V)
					if err == nil && idx >= sharedStringCount {
						return fmt.Errorf("shared string error in '%s' cell %s: references index %d but sharedStrings.xml only has %d entries", name, cell.R, idx, sharedStringCount)
					}
				}

				// Check style index bounds
				if cell.S != "" {
					idx, err := strconv.Atoi(cell.S)
					if err == nil && cellXfCount > 0 && idx >= cellXfCount {
						return fmt.Errorf("style error in '%s' cell %s: references style index %d but styles.xml only has %d cellXf entries", name, cell.R, idx, cellXfCount)
					}
				}
			}
		}
	}

	return nil
}

// relNamespace is the XML namespace for relationship references in OOXML parts.
var relNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

// expectedContentType returns the required content type for known OOXML part paths.
// Returns "" if the path has no specific requirement (may use the Default extension mapping).
func expectedContentType(partPath string) string {
	exact := map[string]string{
		"xl/workbook.xml":      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
		"xl/styles.xml":        "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
		"xl/sharedStrings.xml": "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml",
		"word/document.xml":    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
		"word/styles.xml":      "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
		"ppt/presentation.xml": "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
	}
	if ct, ok := exact[partPath]; ok {
		return ct
	}
	lower := strings.ToLower(partPath)
	prefixes := []struct {
		prefix string
		ct     string
	}{
		{"xl/worksheets/", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"},
		{"xl/drawings/", "application/vnd.openxmlformats-officedocument.drawing+xml"},
		{"xl/charts/", "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"},
		{"ppt/slides/", "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"},
		{"ppt/slidelayouts/", "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"},
		{"ppt/slidemasters/", "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"},
		{"ppt/theme/", "application/vnd.openxmlformats-officedocument.theme+xml"},
	}
	for _, p := range prefixes {
		if strings.HasPrefix(lower, p.prefix) && strings.HasSuffix(lower, ".xml") {
			return p.ct
		}
	}
	return ""
}

