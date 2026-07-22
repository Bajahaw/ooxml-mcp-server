package main

import (
	"context"
	"fmt"
	"log"
	"os"

	"github.com/Bajahaw/ooxml-mcp-server/internal/ooxml"
	"github.com/modelcontextprotocol/go-sdk/mcp"
)

func textResult(text string) *mcp.CallToolResult {
	return &mcp.CallToolResult{
		Content: []mcp.Content{&mcp.TextContent{Text: text}},
	}
}

func errResult(err error) (*mcp.CallToolResult, any, error) {
	return &mcp.CallToolResult{
		Content: []mcp.Content{&mcp.TextContent{Text: err.Error()}},
		IsError: true,
	}, nil, nil
}

// ── list_document_parts ─────────────────────────────────────────────────

type listPartsInput struct {
	Path string `json:"path" jsonschema:"Absolute or relative path to the OOXML document (.docx, .pptx, .xlsx)"`
}

func listDocumentParts(ctx context.Context, req *mcp.CallToolRequest, input listPartsInput) (*mcp.CallToolResult, any, error) {
	out, err := ooxml.ListParts(input.Path)
	if err != nil {
		return errResult(err)
	}
	return textResult(out), nil, nil
}

// ── read_document_part ──────────────────────────────────────────────────

type readPartInput struct {
	Path     string `json:"path" jsonschema:"Absolute or relative path to the OOXML document"`
	PartPath string `json:"part_path" jsonschema:"Path of the part inside the archive, e.g. word/document.xml or xl/worksheets/sheet1.xml"`
}

func readDocumentPart(ctx context.Context, req *mcp.CallToolRequest, input readPartInput) (*mcp.CallToolResult, any, error) {
	out, err := ooxml.ReadPart(input.Path, input.PartPath)
	if err != nil {
		return errResult(err)
	}
	return textResult(out), nil, nil
}

// ── create_document ─────────────────────────────────────────────────────

type createDocumentInput struct {
	Path   string            `json:"path" jsonschema:"Output path for the new document including extension, e.g. ./out/report.docx"`
	Format string            `json:"format" jsonschema:"Document format: docx, pptx, or xlsx. Must match the path extension."`
	Parts  map[string]string `json:"parts,omitempty" jsonschema:"Optional map of part paths to their XML content. Keys are paths like word/document.xml. Values are raw XML strings. Unspecified template parts are included automatically."`
}

func createDocument(ctx context.Context, req *mcp.CallToolRequest, input createDocumentInput) (*mcp.CallToolResult, any, error) {
	out, err := ooxml.CreateDocument(input.Path, input.Format, input.Parts)
	if err != nil {
		return errResult(err)
	}
	return textResult(out), nil, nil
}

// ── write_document_part ─────────────────────────────────────────────────

type writePartsInput struct {
	Path  string            `json:"path" jsonschema:"Path to the OOXML document to modify"`
	Parts map[string]string `json:"parts" jsonschema:"Map of part paths to their XML content. Keys are paths like xl/sharedStrings.xml; values are raw XML strings."`
}

func writeDocumentPart(ctx context.Context, req *mcp.CallToolRequest, input writePartsInput) (*mcp.CallToolResult, any, error) {
	out, err := ooxml.WriteParts(input.Path, input.Parts)
	if err != nil {
		return errResult(err)
	}
	return textResult(out), nil, nil
}

// ── delete_document_part ────────────────────────────────────────────────

type deletePartInput struct {
	Path     string `json:"path" jsonschema:"Path to the OOXML document to modify"`
	PartPath string `json:"part_path" jsonschema:"Path of the part to remove, e.g. word/styles.xml"`
}

func deleteDocumentPart(ctx context.Context, req *mcp.CallToolRequest, input deletePartInput) (*mcp.CallToolResult, any, error) {
	out, err := ooxml.DeletePart(input.Path, input.PartPath)
	if err != nil {
		return errResult(err)
	}
	return textResult(out), nil, nil
}

// ── validate_document ───────────────────────────────────────────────────

type validateInput struct {
	Path string `json:"path" jsonschema:"Path to the OOXML document to validate"`
}

func validateDocument(ctx context.Context, req *mcp.CallToolRequest, input validateInput) (*mcp.CallToolResult, any, error) {
	out, err := ooxml.ValidateDocument(input.Path)
	if err != nil {
		return errResult(err)
	}
	return textResult(out), nil, nil
}

func main() {
	server := mcp.NewServer(&mcp.Implementation{
		Name:    "ooxml-mcp-server",
		Version: "v1.0.0",
	}, nil)

	mcp.AddTool(server, &mcp.Tool{
		Name:        "list_document_parts",
		Description: "List all internal parts (files) inside a ZIP-based Office Open XML document such as .docx, .pptx, or .xlsx. Returns each part's path, size, and whether it is XML or binary. Use this to explore the structure of a document before reading or editing parts.",
	}, listDocumentParts)

	mcp.AddTool(server, &mcp.Tool{
		Name:        "read_document_part",
		Description: "Read the raw XML (or binary) content of a specific part inside a ZIP-based document (.docx, .pptx, .xlsx). Use list_document_parts first to discover available part paths.",
	}, readDocumentPart)

	mcp.AddTool(server, &mcp.Tool{
		Name:        "create_document",
		Description: "Create a new Office Open XML document (.docx, .pptx, or .xlsx). If 'parts' is omitted, a minimal valid document with the standard structure is created. You can supply custom XML parts to override any of the defaults. The resulting file is written to the given path after validation.",
	}, createDocument)

	mcp.AddTool(server, &mcp.Tool{
		Name:        "write_document_part",
		Description: "Write or replace one or more parts inside a ZIP-based document (.docx, .pptx, .xlsx). Provide a 'parts' map of part paths to their XML content. All parts are written together and the document is validated once after — either all changes are saved or none are. Use this to edit XML content, add new slides, modify styles, etc.",
	}, writeDocumentPart)

	mcp.AddTool(server, &mcp.Tool{
		Name:        "delete_document_part",
		Description: "Delete a specific part from a ZIP-based document. Changes are only saved if the resulting document still validates. Use with caution: removing required parts may make the document invalid.",
	}, deleteDocumentPart)

	mcp.AddTool(server, &mcp.Tool{
		Name:        "validate_document",
		Description: "Validate the internal structure of an Office Open XML document (.docx, .pptx, .xlsx). Checks ZIP integrity, XML well-formedness, content types, relationships, and XLSX shared-string/style index bounds.",
	}, validateDocument)

	if err := server.Run(context.Background(), &mcp.StdioTransport{}); err != nil {
		fmt.Fprintln(os.Stderr, err)
		log.Fatal(err)
	}
}