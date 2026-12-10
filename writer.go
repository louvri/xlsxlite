package xlsxlite

import (
	"archive/zip"
	"bytes"
	"errors"
	"fmt"
	"io"
	"math"
	"slices"
	"sort"
	"strconv"
	"strings"
	"time"
	"unicode/utf8"
)

// Writer creates XLSX files using streaming writes.
// Rows are flushed to the underlying zip entry immediately,
// so memory usage stays proportional to a single row regardless of file size.
type Writer struct {
	zw         *zip.Writer
	styles     *StyleSheet
	sheets     []sheetMeta
	sharedStrs *sharedStringWriter
	hasFormula bool // a formula was written: the workbook asks to be recalculated on load
	vmlBlocks  int  // VML shape-id blocks of 1024 taken by earlier sheets' comments
}

type sheetMeta struct {
	config      SheetConfig
	rID         string
	autoFilter  string // range, e.g. "A1:F100"; "" = none
	hasComments bool
}

// NewWriter creates a new streaming XLSX writer that writes to w.
// Typical workflow: register styles via StyleSheet(), create sheets via NewSheet(),
// write rows via SheetWriter.WriteRow(), then call Close() to finalize.
func NewWriter(w io.Writer) *Writer {
	return &Writer{
		zw:         zip.NewWriter(w),
		styles:     NewStyleSheet(),
		sharedStrs: newSharedStringWriter(),
	}
}

// StyleSheet returns the style sheet for registering styles.
// Styles must be registered before writing rows that reference them.
func (w *Writer) StyleSheet() *StyleSheet {
	return w.styles
}

// SheetWriter writes rows to a single worksheet in streaming fashion.
// Rows are flushed immediately on WriteRow, so memory usage is O(1) per row.
type SheetWriter struct {
	parent     *Writer
	zEntry     io.Writer
	config     SheetConfig
	rowNum     int
	sheetIndex int
	buf        bytes.Buffer // reusable buffer for building row XML

	// Written at Close, so kept until then: O(links + comments), not O(rows).
	autoFilter string
	links      []cellLink
	comments   []cellComment
	annotated  map[annotation]struct{} // cells already holding a link or a comment
	closed     bool
}

// Excel's hyperlink limits: past them it reports the file as corrupt.
const (
	maxHyperlinks    = 65_530 // per worksheet
	maxURLLength     = 2_079  // characters
	maxLinkTextChars = 255    // characters of a Location or a Tooltip
)

// ErrSheetClosed is returned by a SheetWriter's methods once it is closed.
var ErrSheetClosed = errors.New("sheet already closed")

type cellLink struct {
	ref string
	Hyperlink
}

type cellComment struct {
	col, row int
	Comment
}

// annotation keys a cell's link or comment: Excel allows one of each per cell.
type annotation struct {
	col, row int
	comment  bool
}

// NewSheet begins a new worksheet. You must call SheetWriter.Close()
// when done writing rows to this sheet before starting another.
func (w *Writer) NewSheet(config SheetConfig) (*SheetWriter, error) {
	idx := len(w.sheets) + 1
	rID := "rId" + strconv.Itoa(idx)
	w.sheets = append(w.sheets, sheetMeta{config: config, rID: rID})

	path := "xl/worksheets/sheet" + strconv.Itoa(idx) + ".xml"
	entry, err := w.zw.Create(path)
	if err != nil {
		return nil, fmt.Errorf("create sheet entry: %w", err)
	}

	sw := &SheetWriter{
		parent:     w,
		zEntry:     entry,
		config:     config,
		sheetIndex: idx,
	}

	// Write sheet header
	if err := sw.writeHeader(); err != nil {
		return nil, err
	}

	return sw, nil
}

func (sw *SheetWriter) writeHeader() error {
	b := &sw.buf
	b.Reset()

	b.WriteString(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`)
	b.WriteByte('\n')
	b.WriteString(`<worksheet xmlns="`)
	b.WriteString(nsSpreadsheetML)
	b.WriteString(`" xmlns:r="`)
	b.WriteString(nsOfficeDocRels)
	b.WriteString(`">`)
	b.WriteByte('\n')

	// The sheet's view, when it has one: its frozen panes and gridlines. Only the first
	// sheet is selected: Excel opens several selected sheets grouped, and an edit to one
	// then changes them all. With none selected, readers open the first.
	frozen := sw.config.FreezeRow > 0 || sw.config.FreezeCol > 0
	if frozen || sw.config.HideGridLines {
		b.WriteString(`<sheetViews><sheetView`)
		if sw.config.HideGridLines {
			b.WriteString(` showGridLines="0"`)
		}
		if sw.sheetIndex == 1 {
			b.WriteString(` tabSelected="1"`)
		}
		b.WriteString(` workbookViewId="0">`)
		if frozen {
			b.WriteString(`<pane`)
			if sw.config.FreezeCol > 0 {
				b.WriteString(` xSplit="`)
				b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(sw.config.FreezeCol), 10))
				b.WriteByte('"')
			}
			if sw.config.FreezeRow > 0 {
				b.WriteString(` ySplit="`)
				b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(sw.config.FreezeRow), 10))
				b.WriteByte('"')
			}
			b.WriteString(` topLeftCell="`)
			b.WriteString(CellRef(sw.config.FreezeCol, sw.config.FreezeRow+1))
			b.WriteString(`" activePane="`)
			b.WriteString(activePane(sw.config.FreezeRow, sw.config.FreezeCol))
			b.WriteString(`" state="frozen"/>`)
		}
		b.WriteString("</sheetView></sheetViews>\n")
	}

	// Column widths
	if len(sw.config.ColWidths) > 0 {
		b.WriteString(`<cols>`)
		cols := make([]int, 0, len(sw.config.ColWidths))
		for col := range sw.config.ColWidths {
			cols = append(cols, col)
		}
		sort.Ints(cols)
		for _, col := range cols {
			colNum := col + 1 // 1-based
			b.WriteString(`<col min="`)
			b.Write(strconv.AppendInt(nil, int64(colNum), 10))
			b.WriteString(`" max="`)
			b.Write(strconv.AppendInt(nil, int64(colNum), 10))
			b.WriteString(`" width="`)
			b.Write(strconv.AppendFloat(nil, sw.config.ColWidths[col], 'g', -1, 64))
			b.WriteString(`" customWidth="1"/>`)
		}
		b.WriteString("</cols>\n")
	}

	b.WriteString("<sheetData>\n")

	_, err := sw.zEntry.Write(b.Bytes())
	return err
}

// WriteRow writes a single row and immediately flushes it to the zip entry.
// Rows must be written in sequential order. If Row.RowIndex is set (> 0),
// it overrides the auto-incremented row number, allowing gaps between rows.
func (sw *SheetWriter) WriteRow(row Row) error {
	if sw.closed {
		return ErrSheetClosed
	}
	rowIdx := sw.rowNum + 1
	if row.RowIndex > 0 {
		rowIdx = row.RowIndex
	}
	for colIdx, cell := range row.Cells {
		if f, ok := cell.Value.(Formula); ok && strings.TrimSpace(f.expr()) == "" {
			return fmt.Errorf("write row: cell %s: empty formula", CellRef(colIdx, rowIdx))
		}
	}
	sw.rowNum = rowIdx

	b := &sw.buf
	b.Reset()

	b.WriteString(`<row r="`)
	b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(rowIdx), 10))
	b.WriteByte('"')
	if row.Height > 0 {
		b.WriteString(` ht="`)
		b.Write(strconv.AppendFloat(b.AvailableBuffer(), row.Height, 'g', -1, 64))
		b.WriteString(`" customHeight="1"`)
	}
	b.WriteByte('>')

	for colIdx, cell := range row.Cells {
		sw.appendCell(b, colIdx, rowIdx, cell)
	}

	b.WriteString("</row>\n")

	_, err := sw.zEntry.Write(b.Bytes())
	return err
}

// activePane is the pane a sheet frozen at rows and cols scrolls: the one below and
// right of the split.
func activePane(rows, cols int) string {
	switch {
	case rows > 0 && cols > 0:
		return "bottomRight"
	case rows > 0:
		return "bottomLeft"
	default:
		return "topRight"
	}
}

func (sw *SheetWriter) appendCell(b *bytes.Buffer, colIdx, rowIdx int, cell Cell) {
	if cell.Type == CellTypeEmpty && cell.Value == nil {
		if cell.StyleID > 0 {
			b.WriteString(`<c r="`)
			appendCellRef(b, colIdx, rowIdx)
			b.WriteString(`" s="`)
			b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(cell.StyleID), 10))
			b.WriteString(`"/>`)
		}
		return
	}

	b.WriteString(`<c r="`)
	appendCellRef(b, colIdx, rowIdx)
	b.WriteByte('"')
	if cell.StyleID > 0 {
		b.WriteString(` s="`)
		b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(cell.StyleID), 10))
		b.WriteByte('"')
	}

	switch v := cell.Value.(type) {
	case string:
		idx := sw.parent.sharedStrs.Add(v)
		b.WriteString(` t="s"><v>`)
		b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(idx), 10))
		b.WriteString(`</v></c>`)

	case float64:
		if math.IsNaN(v) || math.IsInf(v, 0) {
			b.WriteString(`/>`) // no number Excel can hold: an empty cell
			break
		}
		b.WriteString(`><v>`)
		b.Write(strconv.AppendFloat(b.AvailableBuffer(), v, 'f', -1, 64))
		b.WriteString(`</v></c>`)

	case float32:
		if math.IsNaN(float64(v)) || math.IsInf(float64(v), 0) {
			b.WriteString(`/>`)
			break
		}
		b.WriteString(`><v>`)
		b.Write(strconv.AppendFloat(b.AvailableBuffer(), float64(v), 'f', -1, 32))
		b.WriteString(`</v></c>`)

	case int:
		b.WriteString(`><v>`)
		b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(v), 10))
		b.WriteString(`</v></c>`)

	case int64:
		b.WriteString(`><v>`)
		b.Write(strconv.AppendInt(b.AvailableBuffer(), v, 10))
		b.WriteString(`</v></c>`)

	case bool:
		if v {
			b.WriteString(` t="b"><v>1</v></c>`)
		} else {
			b.WriteString(` t="b"><v>0</v></c>`)
		}

	case time.Time:
		serial := TimeToExcelSerial(v)
		b.WriteString(`><v>`)
		b.Write(strconv.AppendFloat(b.AvailableBuffer(), serial, 'f', -1, 64))
		b.WriteString(`</v></c>`)

	case Formula:
		sw.parent.hasFormula = true
		appendFormula(b, v)

	case nil:
		b.WriteString(`/>`)

	default:
		s := fmt.Sprintf("%v", v)
		idx := sw.parent.sharedStrs.Add(s)
		b.WriteString(` t="s"><v>`)
		b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(idx), 10))
		b.WriteString(`</v></c>`)
	}
}

// expr is the formula as the file stores it: without surrounding spaces or a leading "=".
func (f Formula) expr() string {
	return strings.TrimPrefix(strings.TrimSpace(f.Expr), "=")
}

// appendFormula writes a formula cell's type, formula and stored result, from
// after its style attribute to </c>. A NaN or infinite result is not stored.
func appendFormula(b *bytes.Buffer, f Formula) {
	switch r := f.Result.(type) {
	case string:
		b.WriteString(` t="str"`)
	case bool:
		b.WriteString(` t="b"`)
	case float64:
		if math.IsNaN(r) || math.IsInf(r, 0) {
			f.Result = nil
		}
	case float32:
		if math.IsNaN(float64(r)) || math.IsInf(float64(r), 0) {
			f.Result = nil
		}
	}
	b.WriteString(`><f>`)
	appendEscapedXML(b, f.expr())
	b.WriteString(`</f>`)
	switch r := f.Result.(type) {
	case string:
		b.WriteString(`<v>`)
		appendEscapedXML(b, r)
		b.WriteString(`</v>`)
	case bool:
		if r {
			b.WriteString(`<v>1</v>`)
		} else {
			b.WriteString(`<v>0</v>`)
		}
	case float64:
		b.WriteString(`<v>`)
		b.Write(strconv.AppendFloat(b.AvailableBuffer(), r, 'f', -1, 64))
		b.WriteString(`</v>`)
	case float32:
		b.WriteString(`<v>`)
		b.Write(strconv.AppendFloat(b.AvailableBuffer(), float64(r), 'f', -1, 32))
		b.WriteString(`</v>`)
	case int:
		b.WriteString(`<v>`)
		b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(r), 10))
		b.WriteString(`</v>`)
	case int64:
		b.WriteString(`<v>`)
		b.Write(strconv.AppendInt(b.AvailableBuffer(), r, 10))
		b.WriteString(`</v>`)
	case time.Time:
		b.WriteString(`<v>`)
		b.Write(strconv.AppendFloat(b.AvailableBuffer(), TimeToExcelSerial(r), 'f', -1, 64))
		b.WriteString(`</v>`)
	}
	b.WriteString(`</c>`)
}

// checkCell reports whether col (0-based) and row (1-based) are within Excel's limits.
func checkCell(col, row int) error {
	if col < 0 || col >= MaxColumns || row < 1 || row > MaxRows {
		return fmt.Errorf("cell (col %d, row %d) out of range", col, row)
	}
	return nil
}

// annotate records a link or comment on a cell, refusing a second of the same kind.
func (sw *SheetWriter) annotate(col, row int, comment bool) error {
	if sw.closed {
		return ErrSheetClosed
	}
	if err := checkCell(col, row); err != nil {
		return err
	}
	key := annotation{col: col, row: row, comment: comment}
	if _, dup := sw.annotated[key]; dup {
		return fmt.Errorf("cell %s already has one", CellRef(col, row))
	}
	if sw.annotated == nil {
		sw.annotated = make(map[annotation]struct{})
	}
	sw.annotated[key] = struct{}{}
	return nil
}

// AddHyperlink links the cell at col (0-based) and row (1-based); it may be called
// before or after the row is written, until Close. A cell holds one link. Excel's
// limits apply: 65,530 links a sheet, a URL of 2,079 characters, and a Location or
// Tooltip of 255.
func (sw *SheetWriter) AddHyperlink(col, row int, link Hyperlink) error {
	switch {
	case link.URL == "" && link.Location == "":
		return errors.New("add hyperlink: neither URL nor Location")
	case len(sw.links) >= maxHyperlinks:
		return fmt.Errorf("add hyperlink: more than %d on a sheet", maxHyperlinks)
	case utf8.RuneCountInString(link.URL) > maxURLLength:
		return fmt.Errorf("add hyperlink: URL longer than %d characters", maxURLLength)
	case utf8.RuneCountInString(link.Location) > maxLinkTextChars,
		utf8.RuneCountInString(link.Tooltip) > maxLinkTextChars:
		return fmt.Errorf("add hyperlink: Location or Tooltip longer than %d characters", maxLinkTextChars)
	}
	if err := sw.annotate(col, row, false); err != nil {
		return fmt.Errorf("add hyperlink: %w", err)
	}
	sw.links = append(sw.links, cellLink{ref: CellRef(col, row), Hyperlink: link})
	return nil
}

// AddComment notes the cell at col (0-based) and row (1-based); it may be called
// before or after the row is written, until Close. A cell holds one comment.
func (sw *SheetWriter) AddComment(col, row int, c Comment) error {
	if err := sw.annotate(col, row, true); err != nil {
		return fmt.Errorf("add comment: %w", err)
	}
	sw.comments = append(sw.comments, cellComment{col: col, row: row, Comment: c})
	return nil
}

// SetAutoFilter puts filter buttons on the first row of the range (columns 0-based,
// rows 1-based), usually the header row over the rows written. A later call
// replaces an earlier one; it takes effect at Close.
func (sw *SheetWriter) SetAutoFilter(startCol, startRow, endCol, endRow int) error {
	if sw.closed {
		return fmt.Errorf("set autofilter: %w", ErrSheetClosed)
	}
	if err := checkCell(startCol, startRow); err != nil {
		return fmt.Errorf("set autofilter: %w", err)
	}
	if err := checkCell(endCol, endRow); err != nil {
		return fmt.Errorf("set autofilter: %w", err)
	}
	if endCol < startCol || endRow < startRow {
		return errors.New("set autofilter: range ends before it starts")
	}
	sw.autoFilter = RangeRef(startCol, startRow, endCol, endRow)
	return nil
}

// appendCellRef writes a cell reference like "A1" directly into the buffer.
func appendCellRef(b *bytes.Buffer, col, row int) {
	// Column letters
	c := col
	var colBuf [4]byte // max 4 letters for Excel columns
	i := len(colBuf)
	for c >= 0 {
		i--
		colBuf[i] = byte('A' + c%26)
		c = c/26 - 1
	}
	b.Write(colBuf[i:])
	// Row number
	b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(row), 10))
}

// Close finalizes the sheet XML (closes sheetData, writes the autofilter, merge
// cells, hyperlinks and comments). Must be called before creating another sheet
// or closing the Writer.
func (sw *SheetWriter) Close() error {
	if sw.closed {
		return ErrSheetClosed
	}
	sw.closed = true
	b := &sw.buf
	b.Reset()

	b.WriteString("</sheetData>\n")

	if sw.autoFilter != "" {
		b.WriteString(`<autoFilter ref="`)
		b.WriteString(sw.autoFilter)
		b.WriteString("\"/>\n")
	}

	// Merge cells
	if len(sw.config.MergeCells) > 0 {
		b.WriteString(`<mergeCells count="`)
		b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(len(sw.config.MergeCells)), 10))
		b.WriteString(`">`)
		for _, mc := range sw.config.MergeCells {
			b.WriteString(`<mergeCell ref="`)
			b.WriteString(RangeRef(mc.StartCol, mc.StartRow, mc.EndCol, mc.EndRow))
			b.WriteString(`"/>`)
		}
		b.WriteString("</mergeCells>\n")
	}

	// Relationships: rId1..n for the external links, then the comments and their drawing.
	rels := 0
	if len(sw.links) > 0 {
		b.WriteString(`<hyperlinks>`)
		for _, l := range sw.links {
			b.WriteString(`<hyperlink ref="`)
			b.WriteString(l.ref)
			b.WriteByte('"')
			if l.URL != "" {
				rels++
				b.WriteString(` r:id="rId`)
				b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(rels), 10))
				b.WriteByte('"')
			}
			if l.Location != "" {
				b.WriteString(` location="`)
				b.WriteString(escapeXMLAttr(l.Location))
				b.WriteByte('"')
			}
			if l.Tooltip != "" {
				b.WriteString(` tooltip="`)
				b.WriteString(escapeXMLAttr(l.Tooltip))
				b.WriteByte('"')
			}
			b.WriteString(`/>`)
		}
		b.WriteString("</hyperlinks>\n")
	}
	if len(sw.comments) > 0 {
		b.WriteString(`<legacyDrawing r:id="rId`)
		b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(rels+2), 10))
		b.WriteString("\"/>\n")
	}

	b.WriteString(`</worksheet>`)

	if _, err := sw.zEntry.Write(b.Bytes()); err != nil {
		return err
	}

	meta := &sw.parent.sheets[sw.sheetIndex-1]
	meta.autoFilter = sw.autoFilter
	meta.hasComments = len(sw.comments) > 0
	return sw.writeParts(rels)
}

// writeParts writes the sheet's relationships, comments and their VML drawing, the
// parts its hyperlinks and comments need; externalLinks is how many links have a URL.
func (sw *SheetWriter) writeParts(externalLinks int) error {
	if externalLinks == 0 && len(sw.comments) == 0 {
		return nil
	}
	idx := strconv.Itoa(sw.sheetIndex)
	b := &sw.buf
	b.Reset()
	b.WriteString(xmlHeader)
	b.WriteString(`<Relationships xmlns="` + nsRelationships + `">`)
	rels := 0
	for _, l := range sw.links {
		if l.URL == "" {
			continue
		}
		rels++
		b.WriteString(`<Relationship Id="rId`)
		b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(rels), 10))
		b.WriteString(`" Type="` + relTypeHyperlink + `" Target="`)
		b.WriteString(escapeXMLAttr(l.URL))
		b.WriteString(`" TargetMode="External"/>`)
	}
	if len(sw.comments) > 0 {
		b.WriteString(`<Relationship Id="rId` + strconv.Itoa(rels+1) + `" Type="` + relTypeComments + `" Target="../comments` + idx + `.xml"/>`)
		b.WriteString(`<Relationship Id="rId` + strconv.Itoa(rels+2) + `" Type="` + relTypeVMLDrawing + `" Target="../drawings/vmlDrawing` + idx + `.vml"/>`)
	}
	b.WriteString(`</Relationships>`)
	if err := sw.parent.writeEntry("xl/worksheets/_rels/sheet"+idx+".xml.rels", b.Bytes()); err != nil {
		return err
	}
	if len(sw.comments) == 0 {
		return nil
	}

	b.Reset()
	sw.appendComments(b)
	if err := sw.parent.writeEntry("xl/comments"+idx+".xml", b.Bytes()); err != nil {
		return err
	}
	b.Reset()
	sw.appendVML(b)
	return sw.parent.writeEntry("xl/drawings/vmlDrawing"+idx+".vml", b.Bytes())
}

func (sw *SheetWriter) appendComments(b *bytes.Buffer) {
	authors := make(map[string]int)
	var names []string
	for _, c := range sw.comments {
		if _, ok := authors[c.Author]; !ok {
			authors[c.Author] = len(names)
			names = append(names, c.Author)
		}
	}
	b.WriteString(xmlHeader)
	b.WriteString(`<comments xmlns="` + nsSpreadsheetML + `"><authors>`)
	for _, name := range names {
		b.WriteString(`<author>`)
		appendEscapedXML(b, name)
		b.WriteString(`</author>`)
	}
	b.WriteString(`</authors><commentList>`)
	for _, c := range sw.comments {
		b.WriteString(`<comment ref="`)
		appendCellRef(b, c.col, c.row)
		b.WriteString(`" authorId="`)
		b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(authors[c.Author]), 10))
		b.WriteString(`"><text><t xml:space="preserve">`)
		appendEscapedXML(b, c.Text)
		b.WriteString(`</t></text></comment>`)
	}
	b.WriteString(`</commentList></comments>`)
}

// appendVML writes the legacy drawing Excel needs to show the sheet's comments: one
// hidden note box per comment, its shape ids in blocks of 1024 no other sheet uses.
func (sw *SheetWriter) appendVML(b *bytes.Buffer) {
	w := sw.parent
	first := w.vmlBlocks + 1
	w.vmlBlocks += len(sw.comments)/1024 + 1

	b.WriteString(`<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">`)
	b.WriteString(`<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="`)
	for blk := first; blk <= w.vmlBlocks; blk++ {
		if blk > first {
			b.WriteByte(',')
		}
		b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(blk), 10))
	}
	b.WriteString(`"/></o:shapelayout>`)
	b.WriteString(`<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">`)
	b.WriteString(`<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>`)
	for i, c := range sw.comments {
		b.WriteString(`<v:shape id="_x0000_s`)
		b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(first*1024+i+1), 10))
		b.WriteString(`" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:`)
		b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(i+1), 10))
		b.WriteString(`;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">`)
		b.WriteString(`<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>`)
		b.WriteString(`<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>`)
		// Anchor (0-based col, row): from (col+1, row-1) to (col+3, row+3), where Excel
		// puts a new note, moved back inside the sheet at its right and bottom edges.
		b.WriteString(`<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>`)
		left := min(c.col+1, MaxColumns-3)
		top := min(max(c.row-2, 0), MaxRows-5)
		for j, n := range [8]int{left, 15, top, 10, left + 2, 15, top + 4, 4} {
			if j > 0 {
				b.WriteString(", ")
			}
			b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(n), 10))
		}
		b.WriteString(`</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>`)
		b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(c.row-1), 10))
		b.WriteString(`</x:Row><x:Column>`)
		b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(c.col), 10))
		b.WriteString(`</x:Column></x:ClientData></v:shape>`)
	}
	b.WriteString(`</xml>`)
}

func (w *Writer) writeEntry(path string, data []byte) error {
	entry, err := w.zw.Create(path)
	if err != nil {
		return fmt.Errorf("create %s: %w", path, err)
	}
	_, err = entry.Write(data)
	return err
}

// Close finalizes the entire XLSX package by writing styles, shared strings,
// workbook, content types, and relationships, then closes the underlying zip writer.
// All SheetWriters must be closed before calling this method.
func (w *Writer) Close() error {
	// 1. Write shared strings
	if err := w.writeSharedStrings(); err != nil {
		return fmt.Errorf("write shared strings: %w", err)
	}

	// 2. Write styles
	if err := w.writeStyles(); err != nil {
		return fmt.Errorf("write styles: %w", err)
	}

	// 3. Write workbook
	if err := w.writeWorkbook(); err != nil {
		return fmt.Errorf("write workbook: %w", err)
	}

	// 4. Write workbook relationships
	if err := w.writeWorkbookRels(); err != nil {
		return fmt.Errorf("write workbook rels: %w", err)
	}

	// 5. Write root relationships
	if err := w.writeRootRels(); err != nil {
		return fmt.Errorf("write root rels: %w", err)
	}

	// 6. Write content types
	if err := w.writeContentTypes(); err != nil {
		return fmt.Errorf("write content types: %w", err)
	}

	return w.zw.Close()
}

func (w *Writer) writeSharedStrings() error {
	entry, err := w.zw.Create("xl/sharedStrings.xml")
	if err != nil {
		return err
	}
	return w.sharedStrs.writeXML(entry)
}

func (w *Writer) writeStyles() error {
	entry, err := w.zw.Create("xl/styles.xml")
	if err != nil {
		return err
	}
	return w.styles.writeXML(entry)
}

func (w *Writer) writeWorkbook() error {
	entry, err := w.zw.Create("xl/workbook.xml")
	if err != nil {
		return err
	}
	write := func(s string) error {
		_, err := io.WriteString(entry, s)
		return err
	}

	if err := write(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n"); err != nil {
		return err
	}
	if err := write(`<workbook xmlns="` + nsSpreadsheetML + `" xmlns:r="` + nsOfficeDocRels + `">` + "\n"); err != nil {
		return err
	}
	if err := write(`<sheets>` + "\n"); err != nil {
		return err
	}
	for i, sheet := range w.sheets {
		name := escapeXMLAttr(sheetName(sheet.config.Name, i))
		if err := write(`<sheet name="` + name + `" sheetId="` + strconv.Itoa(i+1) + `" r:id="` + sheet.rID + `"/>`); err != nil {
			return err
		}
	}
	if err := write("\n" + `</sheets>` + "\n"); err != nil {
		return err
	}
	if err := w.writeFilterNames(write); err != nil {
		return err
	}
	if w.hasFormula {
		if err := write(`<calcPr fullCalcOnLoad="1"/>` + "\n"); err != nil {
			return err
		}
	}
	return write(`</workbook>`)
}

// writeFilterNames writes the hidden _FilterDatabase name Excel keeps for each
// sheet's autofilter.
func (w *Writer) writeFilterNames(write func(string) error) error {
	var names strings.Builder
	for i, sheet := range w.sheets {
		if sheet.autoFilter == "" {
			continue
		}
		start, end, _ := strings.Cut(sheet.autoFilter, ":")
		names.WriteString(`<definedName name="_xlnm._FilterDatabase" localSheetId="` + strconv.Itoa(i) + `" hidden="1">`)
		names.WriteString(escapeXMLAttr(quoteSheetName(sheetName(sheet.config.Name, i)) + "!" + absoluteRef(start) + ":" + absoluteRef(end)))
		names.WriteString(`</definedName>`)
	}
	if names.Len() == 0 {
		return nil
	}
	return write(`<definedNames>` + names.String() + `</definedNames>` + "\n")
}

// sheetName is the name the workbook gives the sheet at index i.
func sheetName(name string, i int) string {
	if name == "" {
		return "Sheet" + strconv.Itoa(i+1)
	}
	return name
}

// quoteSheetName quotes a sheet name for a formula or defined name.
func quoteSheetName(name string) string {
	return "'" + strings.ReplaceAll(name, "'", "''") + "'"
}

// absoluteRef turns a cell reference like "A1" into "$A$1".
func absoluteRef(ref string) string {
	i := strings.IndexFunc(ref, func(r rune) bool { return r >= '0' && r <= '9' })
	return "$" + ref[:i] + "$" + ref[i:]
}

func (w *Writer) writeWorkbookRels() error {
	entry, err := w.zw.Create("xl/_rels/workbook.xml.rels")
	if err != nil {
		return err
	}
	write := func(s string) error {
		_, err := io.WriteString(entry, s)
		return err
	}

	if err := write(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n"); err != nil {
		return err
	}
	if err := write(`<Relationships xmlns="` + nsRelationships + `">` + "\n"); err != nil {
		return err
	}

	// Sheet relationships
	for i, sheet := range w.sheets {
		if err := write(`<Relationship Id="` + sheet.rID + `" Type="` + relTypeWorksheet + `" Target="worksheets/sheet` + strconv.Itoa(i+1) + `.xml"/>`); err != nil {
			return err
		}
	}

	// Styles relationship
	stylesRID := "rId" + strconv.Itoa(len(w.sheets)+1)
	if err := write(`<Relationship Id="` + stylesRID + `" Type="` + relTypeStyles + `" Target="styles.xml"/>`); err != nil {
		return err
	}

	// Shared strings relationship
	ssRID := "rId" + strconv.Itoa(len(w.sheets)+2)
	if err := write(`<Relationship Id="` + ssRID + `" Type="` + relTypeSharedStrings + `" Target="sharedStrings.xml"/>`); err != nil {
		return err
	}

	return write("\n" + `</Relationships>`)
}

func (w *Writer) writeRootRels() error {
	entry, err := w.zw.Create("_rels/.rels")
	if err != nil {
		return err
	}
	write := func(s string) error {
		_, err := io.WriteString(entry, s)
		return err
	}

	if err := write(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n"); err != nil {
		return err
	}
	if err := write(`<Relationships xmlns="` + nsRelationships + `">` + "\n"); err != nil {
		return err
	}
	if err := write(`<Relationship Id="rId1" Type="` + nsOfficeDocRels + `/officeDocument" Target="xl/workbook.xml"/>`); err != nil {
		return err
	}
	return write("\n" + `</Relationships>`)
}

func (w *Writer) writeContentTypes() error {
	entry, err := w.zw.Create("[Content_Types].xml")
	if err != nil {
		return err
	}
	write := func(s string) error {
		_, err := io.WriteString(entry, s)
		return err
	}

	if err := write(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n"); err != nil {
		return err
	}
	if err := write(`<Types xmlns="` + nsContentTypes + `">` + "\n"); err != nil {
		return err
	}
	if err := write(`<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` + "\n"); err != nil {
		return err
	}
	if err := write(`<Default Extension="xml" ContentType="application/xml"/>` + "\n"); err != nil {
		return err
	}
	if slices.ContainsFunc(w.sheets, func(s sheetMeta) bool { return s.hasComments }) {
		if err := write(`<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>` + "\n"); err != nil {
			return err
		}
	}

	// Workbook
	if err := write(`<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` + "\n"); err != nil {
		return err
	}

	// Sheets
	ct := "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
	for i, sheet := range w.sheets {
		if err := write(`<Override PartName="/xl/worksheets/sheet` + strconv.Itoa(i+1) + `.xml" ContentType="` + ct + `"/>` + "\n"); err != nil {
			return err
		}
		if !sheet.hasComments {
			continue
		}
		if err := write(`<Override PartName="/xl/comments` + strconv.Itoa(i+1) + `.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>` + "\n"); err != nil {
			return err
		}
	}

	// Styles
	if err := write(`<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` + "\n"); err != nil {
		return err
	}

	// Shared strings
	if err := write(`<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>` + "\n"); err != nil {
		return err
	}

	return write(`</Types>`)
}

// ──────────────────────────────────────────────
// Shared string writer (write-side only, minimal memory)
// ──────────────────────────────────────────────

// sharedStringWriter collects unique strings during writing.
// It uses a map for dedup but only stores each unique string once.
type sharedStringWriter struct {
	strings []string
	index   map[string]int
}

func newSharedStringWriter() *sharedStringWriter {
	return &sharedStringWriter{
		index: make(map[string]int),
	}
}

func (ss *sharedStringWriter) Add(s string) int {
	if idx, ok := ss.index[s]; ok {
		return idx
	}
	idx := len(ss.strings)
	ss.strings = append(ss.strings, s)
	ss.index[s] = idx
	return idx
}

func (ss *sharedStringWriter) writeXML(w io.Writer) error {
	var b bytes.Buffer
	// Guard against integer overflow on 32-bit systems
	if len(ss.strings) < 1<<20 {
		b.Grow(64 * len(ss.strings))
	}

	b.WriteString(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`)
	b.WriteByte('\n')
	b.WriteString(`<sst xmlns="`)
	b.WriteString(nsSpreadsheetML)
	b.WriteString(`" count="`)
	b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(len(ss.strings)), 10))
	b.WriteString(`" uniqueCount="`)
	b.Write(strconv.AppendInt(b.AvailableBuffer(), int64(len(ss.strings)), 10))
	b.WriteString(`">`)

	// Flush in chunks to avoid building one giant buffer
	const flushThreshold = 32 * 1024
	for _, s := range ss.strings {
		b.WriteString(`<si><t>`)
		appendEscapedXML(&b, s)
		b.WriteString(`</t></si>`)

		if b.Len() >= flushThreshold {
			if _, err := w.Write(b.Bytes()); err != nil {
				return err
			}
			b.Reset()
		}
	}

	b.WriteString(`</sst>`)
	_, err := w.Write(b.Bytes())
	return err
}

// appendEscapedXML writes s as XML character data.
func appendEscapedXML(b *bytes.Buffer, s string) {
	appendEscaped(b, s, false)
}

// appendEscaped writes s as XML character data, or as an attribute value when attr
// is set. Markup characters become entities, and what XML 1.0 does not allow (control
// characters, U+FFFE, U+FFFF and invalid UTF-8) becomes U+FFFD, so no value can leave
// a part malformed. A carriage return, and in an attribute a tab or newline too, is
// written as a character reference, which a parser would otherwise turn into a newline
// or a space.
func appendEscaped(b *bytes.Buffer, s string, attr bool) {
	last := 0
	for i := 0; i < len(s); {
		c, size := s[i], 1
		var esc string
		switch {
		case c == '&':
			esc = "&amp;"
		case c == '<':
			esc = "&lt;"
		case c == '>':
			esc = "&gt;"
		case c == '"' && attr:
			esc = "&quot;"
		case c == '\t' || c == '\n' || c == '\r':
			if !attr && c != '\r' {
				i++
				continue
			}
			esc = "&#" + strconv.Itoa(int(c)) + ";"
		case c < 0x20:
			esc = "\uFFFD"
		case c < utf8.RuneSelf:
			i++
			continue
		default:
			r, n := utf8.DecodeRuneInString(s[i:])
			if (r != utf8.RuneError || n > 1) && r != 0xFFFE && r != 0xFFFF {
				i += n
				continue
			}
			esc, size = "\uFFFD", n
		}
		b.WriteString(s[last:i])
		b.WriteString(esc)
		i += size
		last = i
	}
	b.WriteString(s[last:])
}
