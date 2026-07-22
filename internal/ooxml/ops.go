package ooxml

import (
	"archive/zip"
	"bytes"
	"encoding/json"
	"fmt"
	"io"
	"os"
	"path"
	"path/filepath"
	"strings"
)

// ListParts lists all internal parts of an OOXML document at the given path.
func ListParts(filePath string) (string, error) {
	r, err := zip.OpenReader(filePath)
	if err != nil {
		return "", fmt.Errorf("error opening document archive: %v", err)
	}
	defer r.Close()

	type entry struct {
		Path string `json:"path"`
		Size uint64 `json:"size"`
		Type string `json:"type"`
	}

	entries := make([]entry, 0, len(r.File))
	for _, f := range r.File {
		kind := "binary"
		lower := strings.ToLower(f.Name)
		if strings.HasSuffix(lower, ".xml") || strings.HasSuffix(lower, ".rels") ||
			lower == "[content_types].xml" {
			kind = "xml"
		} else if strings.HasSuffix(lower, ".txt") || strings.HasSuffix(lower, ".csv") {
			kind = "text"
		}
		entries = append(entries, entry{
			Path: f.Name,
			Size: f.UncompressedSize64,
			Type: kind,
		})
	}

	out, err := json.MarshalIndent(entries, "", "  ")
	if err != nil {
		return "", err
	}
	return string(out), nil
}

// ReadPart reads the content of a specific part inside an OOXML document.
func ReadPart(filePath, partPath string) (string, error) {
	r, err := zip.OpenReader(filePath)
	if err != nil {
		return "", fmt.Errorf("error opening document archive: %v", err)
	}
	defer r.Close()

	for _, f := range r.File {
		if f.Name == partPath {
			rc, err := f.Open()
			if err != nil {
				return "", fmt.Errorf("error reading part: %v", err)
			}
			defer rc.Close()

			data, err := io.ReadAll(rc)
			if err != nil {
				return "", fmt.Errorf("error reading part content: %v", err)
			}
			return string(data), nil
		}
	}

	return "", fmt.Errorf("part '%s' not found in document", partPath)
}

// CreateDocument creates a new OOXML document at the given path.
// format must be one of: docx, pptx, xlsx.
// parts is optional; template defaults are used for any omitted parts.
func CreateDocument(filePath, format string, parts map[string]string) (string, error) {
	if filePath == "" || format == "" {
		return "", fmt.Errorf("path and format are required")
	}

	format = strings.ToLower(format)

	// Validate that file extension matches the declared format
	ext := strings.TrimPrefix(strings.ToLower(path.Ext(filePath)), ".")
	if ext != format {
		return "", fmt.Errorf("file path extension '.%s' does not match format '%s'", ext, format)
	}

	template, ok := minimalTemplates[format]
	if !ok {
		return "", fmt.Errorf("unsupported format '%s'; supported: docx, pptx, xlsx", format)
	}

	merged := make(map[string]string, len(template)+len(parts))
	for k, v := range template {
		merged[k] = v
	}
	for k, v := range parts {
		merged[k] = v
	}

	buf, err := buildZip(merged)
	if err != nil {
		return "", fmt.Errorf("error creating document: %v", err)
	}

	if err := validateOfficeZip(buf.Bytes()); err != nil {
		return "", fmt.Errorf("validation failed. file was NOT saved.\nerror: %v", err)
	}

	if err := os.MkdirAll(filepath.Dir(filePath), 0o755); err != nil {
		return "", fmt.Errorf("error creating directory: %v", err)
	}

	if err := os.WriteFile(filePath, buf.Bytes(), 0o644); err != nil {
		return "", fmt.Errorf("error saving document: %v", err)
	}

	abs, _ := filepath.Abs(filePath)
	return fmt.Sprintf("Created '%s' (%s, %d bytes). Path: %s", filepath.Base(filePath), format, buf.Len(), abs), nil
}

// WriteParts writes or replaces one or more parts inside an OOXML document.
// All parts are written together and the document is validated once after —
// either all changes are saved or none are.
func WriteParts(filePath string, parts map[string]string) (string, error) {
	if len(parts) == 0 {
		return "", fmt.Errorf("'parts' is required and must contain at least one entry")
	}

	r, err := zip.OpenReader(filePath)
	if err != nil {
		return "", fmt.Errorf("error opening document archive: %v", err)
	}
	defer r.Close()

	var buf bytes.Buffer
	w := zip.NewWriter(&buf)

	replaced := make(map[string]bool)
	for _, f := range r.File {
		fw, err := w.Create(f.Name)
		if err != nil {
			return "", fmt.Errorf("error writing archive: %v", err)
		}

		if newContent, ok := parts[f.Name]; ok {
			if _, err := fw.Write([]byte(newContent)); err != nil {
				return "", fmt.Errorf("error writing part: %v", err)
			}
			replaced[f.Name] = true
		} else {
			rc, err := f.Open()
			if err != nil {
				return "", fmt.Errorf("error reading original part: %v", err)
			}
			if _, err := io.Copy(fw, rc); err != nil {
				rc.Close()
				return "", fmt.Errorf("error copying part: %v", err)
			}
			rc.Close()
		}
	}

	for name, content := range parts {
		if replaced[name] {
			continue
		}
		fw, err := w.Create(name)
		if err != nil {
			return "", fmt.Errorf("error adding new part: %v", err)
		}
		if _, err := fw.Write([]byte(content)); err != nil {
			return "", fmt.Errorf("error writing new part: %v", err)
		}
	}

	if err := w.Close(); err != nil {
		return "", fmt.Errorf("error finalizing archive: %v", err)
	}

	if err := validateOfficeZip(buf.Bytes()); err != nil {
		return "", fmt.Errorf("validation failed. changes were NOT saved.\nerror: %v", err)
	}

	if err := os.WriteFile(filePath, buf.Bytes(), 0o644); err != nil {
		return "", fmt.Errorf("error saving modified document: %v", err)
	}

	var updated, added []string
	for name := range parts {
		if replaced[name] {
			updated = append(updated, name)
		} else {
			added = append(added, name)
		}
	}

	var summary []string
	if len(updated) > 0 {
		summary = append(summary, fmt.Sprintf("Updated: %v", updated))
	}
	if len(added) > 0 {
		summary = append(summary, fmt.Sprintf("Added: %v", added))
	}

	return fmt.Sprintf("Wrote %d part(s) to %s (%d bytes). %s", len(parts), filePath, buf.Len(), strings.Join(summary, ". ")), nil
}

// DeletePart removes a specific part from an OOXML document.
// Changes are only saved if the resulting document still validates.
func DeletePart(filePath, partPath string) (string, error) {
	r, err := zip.OpenReader(filePath)
	if err != nil {
		return "", fmt.Errorf("error opening document archive: %v", err)
	}
	defer r.Close()

	var buf bytes.Buffer
	w := zip.NewWriter(&buf)
	found := false

	for _, f := range r.File {
		if f.Name == partPath {
			found = true
			continue
		}

		fw, err := w.Create(f.Name)
		if err != nil {
			return "", fmt.Errorf("error writing archive: %v", err)
		}

		rc, err := f.Open()
		if err != nil {
			return "", fmt.Errorf("error reading part: %v", err)
		}
		if _, err := io.Copy(fw, rc); err != nil {
			rc.Close()
			return "", fmt.Errorf("error copying part: %v", err)
		}
		rc.Close()
	}

	if !found {
		return "", fmt.Errorf("part '%s' not found in document", partPath)
	}

	if err := w.Close(); err != nil {
		return "", fmt.Errorf("error finalizing archive: %v", err)
	}

	if err := validateOfficeZip(buf.Bytes()); err != nil {
		return "", fmt.Errorf("validation failed. deletion was NOT saved because it corrupts the document.\nerror: %v", err)
	}

	if err := os.WriteFile(filePath, buf.Bytes(), 0o644); err != nil {
		return "", fmt.Errorf("error saving modified document: %v", err)
	}

	return fmt.Sprintf("Deleted part '%s' from %s (%d bytes).", partPath, filePath, buf.Len()), nil
}

// ValidateDocument validates the internal structure of an OOXML document on disk.
func ValidateDocument(filePath string) (string, error) {
	data, err := os.ReadFile(filePath)
	if err != nil {
		return "", fmt.Errorf("error reading file: %v", err)
	}
	if err := validateOfficeZip(data); err != nil {
		return "", fmt.Errorf("validation failed: %v", err)
	}
	return fmt.Sprintf("Document '%s' is valid (%d bytes).", filePath, len(data)), nil
}