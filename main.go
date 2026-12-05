//go:build js && wasm

package main

import (
	"archive/zip"
	"bytes"
	"fmt"
	"io"
	"math"
	"regexp"
	"runtime"
	"strings"
	"syscall/js"

	"github.com/xuri/excelize/v2"
)

const (
	// Piso de legibilidad en modo automático (68%–70% mantiene textos de 10pt totalmente legibles
	// y permite agrupar columnas irregulares sin dejar páginas a la mitad).
	minAutoScaleFloor = 0.68
	// Umbral mínimo deseable de ocupación horizontal de cada página Carta (evita hojas a la mitad).
	minDesiredPageFill = 0.68
	// Umbral para advertir pérdida de legibilidad cuando el usuario fuerza modo manual.
	warnManualScale = 0.68
	// Máxima fracción del alto de página que pueden ocupar las filas repetidas (Print_Titles).
	// Si las superan, se desactivan para que quepan varias filas de datos por página.
	maxTitlesPageShare = 0.30
)

var (
	reRowBreaksBlock = regexp.MustCompile(`(?s)<rowBreaks\b[^>]*>.*?</rowBreaks>`)
	reRowBreaksSelf  = regexp.MustCompile(`<rowBreaks\b[^>]*/>`)
	reColBreaksBlock = regexp.MustCompile(`(?s)<colBreaks\b[^>]*>.*?</colBreaks>`)
	reColBreaksSelf  = regexp.MustCompile(`<colBreaks\b[^>]*/>`)
)

func jsError(msg string) map[string]any {
	return map[string]any{
		"error": msg,
	}
}

// limpiarSaltosManualesXLSX elimina etiquetas <colBreaks> y <rowBreaks> heredadas en las hojas XML
// para evitar que saltos manuales antiguos obliguen a Excel a generar páginas cortadas a la mitad.
func limpiarSaltosManualesXLSX(inputBytes []byte) []byte {
	zr, err := zip.NewReader(bytes.NewReader(inputBytes), int64(len(inputBytes)))
	if err != nil {
		return inputBytes
	}

	needsClean := false
	for _, zf := range zr.File {
		if strings.HasPrefix(zf.Name, "xl/worksheets/sheet") && strings.HasSuffix(zf.Name, ".xml") {
			rc, openErr := zf.Open()
			if openErr != nil {
				continue
			}
			data, readErr := io.ReadAll(rc)
			_ = rc.Close()
			if readErr == nil && (bytes.Contains(data, []byte("colBreaks")) || bytes.Contains(data, []byte("rowBreaks"))) {
				needsClean = true
				break
			}
		}
	}

	if !needsClean {
		return inputBytes
	}

	var outBuf bytes.Buffer
	zw := zip.NewWriter(&outBuf)

	for _, zf := range zr.File {
		rc, openErr := zf.Open()
		if openErr != nil {
			return inputBytes
		}
		data, readErr := io.ReadAll(rc)
		_ = rc.Close()
		if readErr != nil {
			return inputBytes
		}

		if strings.HasPrefix(zf.Name, "xl/worksheets/sheet") && strings.HasSuffix(zf.Name, ".xml") {
			data = reRowBreaksBlock.ReplaceAll(data, nil)
			data = reRowBreaksSelf.ReplaceAll(data, nil)
			data = reColBreaksBlock.ReplaceAll(data, nil)
			data = reColBreaksSelf.ReplaceAll(data, nil)
		}

		hdr := zf.FileHeader
		hdr.Method = zip.Deflate
		w, createErr := zw.CreateHeader(&hdr)
		if createErr != nil {
			return inputBytes
		}
		if _, writeErr := w.Write(data); writeErr != nil {
			return inputBytes
		}
	}

	if err := zw.Close(); err != nil {
		return inputBytes
	}
	return outBuf.Bytes()
}

// extraerColumnaDeRef extrae las letras de columna de una referencia tipo "$A$1" -> columna numérica 1.
func extraerColumnaDeRef(cellRef string) int {
	clean := strings.ReplaceAll(strings.TrimSpace(cellRef), "$", "")
	letters := strings.Builder{}
	for _, ch := range clean {
		if (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') {
			letters.WriteRune(ch)
		} else {
			break
		}
	}
	if letters.Len() == 0 {
		return 0
	}
	colNum, err := excelize.ColumnNameToNumber(letters.String())
	if err != nil {
		return 0
	}
	return colNum
}

// detectarRangoPrintArea obtiene [firstCol, lastCol] si la hoja tiene un área de impresión (_xlnm.Print_Area).
func detectarRangoPrintArea(f *excelize.File, sheet string) (int, int, bool) {
	for _, dn := range f.GetDefinedName() {
		if dn.Name != "_xlnm.Print_Area" {
			continue
		}
		ref := strings.TrimSpace(dn.RefersTo)
		ref = strings.TrimPrefix(ref, "=")

		matchesSheet := strings.EqualFold(dn.Scope, sheet)
		if bangIdx := strings.LastIndex(ref, "!"); bangIdx != -1 {
			sheetPart := strings.Trim(ref[:bangIdx], "'")
			sheetPart = strings.ReplaceAll(sheetPart, "''", "'")
			if strings.EqualFold(sheetPart, sheet) {
				matchesSheet = true
			} else {
				matchesSheet = false
			}
			ref = ref[bangIdx+1:]
		}

		if !matchesSheet {
			continue
		}

		// Si hay múltiples áreas separadas por coma, considerar el bloque principal.
		if commaIdx := strings.Index(ref, ","); commaIdx != -1 {
			ref = ref[:commaIdx]
		}
		parts := strings.Split(ref, ":")
		if len(parts) == 2 {
			c1 := extraerColumnaDeRef(parts[0])
			c2 := extraerColumnaDeRef(parts[1])
			if c1 > 0 && c2 >= c1 {
				return c1, c2, true
			}
		}
	}
	return 0, 0, false
}

// obtenerAnchosColumnasPulgadas devuelve el slice con el ancho real en pulgadas de cada columna visible imprimible.
func obtenerAnchosColumnasPulgadas(f *excelize.File, sheet string) []float64 {
	firstCol, lastCol, hasPrintArea := detectarRangoPrintArea(f, sheet)

	if !hasPrintArea {
		firstCol = 1
		lastCol = 0

		rows, err := f.Rows(sheet)
		if err == nil {
			scanned := 0
			for rows.Next() {
				cols, colErr := rows.Columns()
				if colErr != nil {
					continue
				}
				rowLast := 0
				for idx := len(cols) - 1; idx >= 0; idx-- {
					if strings.TrimSpace(cols[idx]) != "" {
						rowLast = idx + 1
						break
					}
				}
				if rowLast > lastCol {
					lastCol = rowLast
				}
				if rowLast > 0 {
					scanned++
					if scanned >= 300 {
						break
					}
				}
			}
			_ = rows.Close()
		}

		// Incluir también celdas combinadas (muy común en encabezados de flujogramas y plantillas).
		if merges, mErr := f.GetMergeCells(sheet); mErr == nil {
			for _, mc := range merges {
				endAxis := mc.GetEndAxis()
				if cEnd := extraerColumnaDeRef(endAxis); cEnd > lastCol {
					lastCol = cEnd
				}
			}
		}

		if lastCol <= 0 {
			lastCol = 1
		}
	}

	widths := make([]float64, 0, lastCol-firstCol+1)
	for c := firstCol; c <= lastCol; c++ {
		colName, err := excelize.ColumnNumberToName(c)
		if err != nil {
			continue
		}
		if visible, vErr := f.GetColVisible(sheet, colName); vErr == nil && !visible {
			continue
		}
		w, err := f.GetColWidth(sheet, colName)
		if err != nil || w <= 0 {
			w = 8.43
		}
		// Conversión métrica interna de Excel: ~(7 * anchoCaracteres + 5) píxeles a 96 DPI.
		widths = append(widths, (7.0*w+5.0)/96.0)
	}

	if len(widths) == 0 {
		return []float64{0.67}
	}
	return widths
}

// infoTitulos describe el defined name _xlnm.Print_Titles (filas/columnas repetidas) de una hoja.
type infoTitulos struct {
	found    bool
	rowStart int
	rowEnd   int
	colsPart string // parte de columnas repetidas (ej. $A:$B), se conserva siempre
}

// detectarTitulosRepetidos lee _xlnm.Print_Titles de la hoja (formato "'Hoja'!$1:$11" o "'Hoja'!$A:$B,'Hoja'!$1:$11").
func detectarTitulosRepetidos(f *excelize.File, sheet string) infoTitulos {
	info := infoTitulos{}
	for _, dn := range f.GetDefinedName() {
		if dn.Name != "_xlnm.Print_Titles" || !strings.EqualFold(dn.Scope, sheet) {
			continue
		}
		for _, part := range strings.Split(strings.TrimPrefix(strings.TrimSpace(dn.RefersTo), "="), ",") {
			ref := part
			if bang := strings.LastIndex(ref, "!"); bang != -1 {
				ref = ref[bang+1:]
			}
			ref = strings.ReplaceAll(strings.TrimSpace(ref), "$", "")
			bounds := strings.Split(ref, ":")
			if len(bounds) != 2 {
				continue
			}
			var r1, r2 int
			if _, e1 := fmt.Sscanf(bounds[0], "%d", &r1); e1 == nil {
				if _, e2 := fmt.Sscanf(bounds[1], "%d", &r2); e2 == nil && r1 > 0 && r2 >= r1 {
					info.found = true
					info.rowStart, info.rowEnd = r1, r2
					continue
				}
			}
			// Parte de columnas repetidas: se conserva tal cual.
			info.colsPart = "'" + strings.ReplaceAll(sheet, "'", "''") + "'!$" + bounds[0] + ":$" + bounds[1]
		}
	}
	return info
}

// alturaFilasPulgadas suma la altura visible de las filas [r1, r2] en pulgadas a escala 100%.
func alturaFilasPulgadas(f *excelize.File, sheet string, r1, r2 int) float64 {
	totalPt := 0.0
	for r := r1; r <= r2; r++ {
		if vis, err := f.GetRowVisible(sheet, r); err == nil && !vis {
			continue
		}
		h, err := f.GetRowHeight(sheet, r)
		if err != nil || h <= 0 {
			h = 15
		}
		totalPt += h
	}
	return totalPt / 72.0
}

// quitarTitulosFilasRepetidas elimina solo las filas repetidas, conservando columnas repetidas si existían.
func quitarTitulosFilasRepetidas(f *excelize.File, sheet string, info infoTitulos) error {
	if err := f.DeleteDefinedName(&excelize.DefinedName{Name: "_xlnm.Print_Titles", Scope: sheet}); err != nil {
		return err
	}
	if info.colsPart != "" {
		return f.SetDefinedName(&excelize.DefinedName{Name: "_xlnm.Print_Titles", RefersTo: info.colsPart, Scope: sheet})
	}
	return nil
}

// estimarPaginasAlto reparte las filas imprimibles (sin partir filas) y devuelve cuántas páginas de alto salen
// y cuál es la fila más alta (en pulgadas ya escaladas).
func estimarPaginasAlto(f *excelize.File, sheet string, firstRow, lastRow int, scale, pageHIn, titlesScaledIn float64) (pages int, tallestRowIn float64) {
	cur := 0.0
	pages = 1
	for r := firstRow; r <= lastRow; r++ {
		if vis, err := f.GetRowVisible(sheet, r); err == nil && !vis {
			continue
		}
		h, err := f.GetRowHeight(sheet, r)
		if err != nil || h <= 0 {
			h = 15
		}
		hIn := h / 72.0 * scale
		if hIn > tallestRowIn {
			tallestRowIn = hIn
		}
		cap := pageHIn - titlesScaledIn
		if cur > 0 && cur+hIn > cap {
			pages++
			cur = hIn
		} else {
			cur += hIn
		}
	}
	return pages, tallestRowIn
}

type resultadoSimulacion struct {
	requestedK  int
	actualPages int
	scale       float64
	minFill     float64
	avgFill     float64
}

// simularPaginacionExcel emula exactamente cómo Excel agrupa columnas indivisibles de izquierda a derecha
// cuando se configura FitToWidth = k, calculando qué tan llenas y uniformes quedan todas las páginas.
func simularPaginacionExcel(colsIn []float64, printableIn float64, k int) resultadoSimulacion {
	agrupar := func(capacidadIn float64) []float64 {
		bins := make([]float64, 0, k+2)
		actual := 0.0
		for _, w := range colsIn {
			if actual > 0 && actual+w > capacidadIn+1e-9 {
				bins = append(bins, actual)
				actual = w
			} else {
				actual += w
			}
		}
		if actual > 0 {
			bins = append(bins, actual)
		}
		return bins
	}

	bins100 := agrupar(printableIn)
	if len(bins100) <= k {
		minFill := 1.0
		sumFill := 0.0
		for _, b := range bins100 {
			fill := math.Min(1.0, b/printableIn)
			if fill < minFill {
				minFill = fill
			}
			sumFill += fill
		}
		return resultadoSimulacion{
			requestedK:  k,
			actualPages: len(bins100),
			scale:       1.0,
			minFill:     minFill,
			avgFill:     sumFill / float64(len(bins100)),
		}
	}

	maxCol, total := 0.0, 0.0
	for _, w := range colsIn {
		if w > maxCol {
			maxCol = w
		}
		total += w
	}

	lo, hi := maxCol, total
	for iter := 0; iter < 40; iter++ {
		mid := (lo + hi) / 2.0
		if len(agrupar(mid)) <= k {
			hi = mid
		} else {
			lo = mid
		}
	}

	bins := agrupar(hi)
	maxBin := 0.0
	for _, b := range bins {
		if b > maxBin {
			maxBin = b
		}
	}

	scale := math.Min(1.0, printableIn/maxBin)
	minFill := 1.0
	sumFill := 0.0
	for _, b := range bins {
		fill := (b * scale) / printableIn
		if fill < minFill {
			minFill = fill
		}
		sumFill += fill
	}

	return resultadoSimulacion{
		requestedK:  k,
		actualPages: len(bins),
		scale:       scale,
		minFill:     minFill,
		avgFill:     sumFill / float64(len(bins)),
	}
}

// resolverPaginasOptimas elige la cantidad de páginas de ancho (si requestedWidth == 0) maximizando
// tanto la uniformidad de tamaño entre páginas (sin páginas a la mitad) como la legibilidad del texto.
func resolverPaginasOptimas(colsIn []float64, orientation string, marginLeftRightIn float64, requestedWidth int) resultadoSimulacion {
	paperWidthIn := 11.0
	if orientation == "portrait" {
		paperWidthIn = 8.5
	}
	printableIn := paperWidthIn - (2.0 * marginLeftRightIn)
	if printableIn <= 1.0 {
		printableIn = paperWidthIn
	}

	if requestedWidth > 0 {
		return simularPaginacionExcel(colsIn, printableIn, requestedWidth)
	}

	// Si toda la tabla entra en 1 sola página Carta con escala >= 72%, no partirla nunca.
	r1 := simularPaginacionExcel(colsIn, printableIn, 1)
	if r1.scale >= 0.72 {
		return r1
	}

	bestScore := -1e9
	best := r1

	for k := 1; k <= 12; k++ {
		r := simularPaginacionExcel(colsIn, printableIn, k)
		if k > 1 && r.actualPages < k {
			continue
		}
		if r.scale < minAutoScaleFloor {
			continue
		}

		// Función objetivo: prioriza que ninguna página quede a la mitad (minFill alto)
		// y que el aprovechamiento promedio de las hojas Carta sea uniforme, manteniendo buena escala.
		score := (r.minFill * 2.2) + (r.avgFill * 1.0) + (math.Min(r.scale, 0.92) * 0.8)
		if r.minFill < minDesiredPageFill {
			score -= (minDesiredPageFill - r.minFill) * 5.0
		}

		if score > bestScore {
			bestScore = score
			best = r
		}
	}

	if bestScore < -1e8 {
		// Respaldo para sábanas extremadamente anchas (>12 páginas incluso al 68%).
		total := 0.0
		for _, w := range colsIn {
			total += w
		}
		fallbackK := int(math.Ceil(total / (printableIn / minAutoScaleFloor)))
		if fallbackK < 1 {
			fallbackK = 1
		}
		if fallbackK > 15 {
			fallbackK = 15
		}
		return simularPaginacionExcel(colsIn, printableIn, fallbackK)
	}

	return best
}

func formatearExcelGo(_ js.Value, args []js.Value) (result any) {
	defer func() {
		if r := recover(); r != nil {
			result = jsError(fmt.Sprintf("error interno inesperado en motor WASM: %v", r))
		}
		runtime.GC()
	}()

	if len(args) < 3 {
		return jsError("se requieren 3 parámetros: (bytesUint8Array, hojasAncho, orientacion)")
	}

	jsBytes := args[0]
	if jsBytes.IsUndefined() || jsBytes.IsNull() || jsBytes.Get("byteLength").IsUndefined() {
		return jsError("el primer parámetro debe ser un Uint8Array válido")
	}

	byteLen := jsBytes.Get("byteLength").Int()
	if byteLen <= 0 {
		return jsError("el archivo recibido está vacío")
	}

	requestedWidth := args[1].Int()
	if requestedWidth < 0 {
		requestedWidth = 0
	} else if requestedWidth > 10 {
		requestedWidth = 10
	}

	orientation := strings.ToLower(strings.TrimSpace(args[2].String()))
	if orientation != "landscape" && orientation != "portrait" {
		orientation = "landscape"
	}

	inputBytes := make([]byte, byteLen)
	copied := js.CopyBytesToGo(inputBytes, jsBytes)
	if copied != byteLen {
		return jsError("no se pudieron copiar todos los bytes del archivo a memoria WASM")
	}

	// Limpiar saltos manuales heredados (<colBreaks> / <rowBreaks>) antes de abrir el libro.
	cleanedBytes := limpiarSaltosManualesXLSX(inputBytes)
	inputBytes = nil

	f, err := excelize.OpenReader(bytes.NewReader(cleanedBytes))
	if err != nil {
		return jsError(fmt.Sprintf("no se pudo abrir el archivo .xlsx (verifique que no esté dañado ni protegido con contraseña): %v", err))
	}
	defer func() {
		_ = f.Close()
	}()
	cleanedBytes = nil

	sheets := f.GetSheetList()
	if len(sheets) == 0 {
		return jsError("el documento no contiene hojas de cálculo visibles para formatear")
	}

	fitToPage := true
	paperSize := 1   // 1 = Tamaño Carta (US Letter 8.5" x 11")
	fitToHeight := 0 // 0 = Alto automático hacia abajo
	pageOrder := "overThenDown"
	marginBody := 0.2
	marginHF := 0.1
	viewMode := "pageBreakPreview"

	resumenHojas := make([]string, 0, len(sheets))
	alertas := make([]string, 0)

	for _, sheet := range sheets {
		colWidths := obtenerAnchosColumnasPulgadas(f, sheet)
		sim := resolverPaginasOptimas(colWidths, orientation, marginBody, requestedWidth)

		sheetFitWidth := sim.requestedK
		scalePct := int(math.Round(sim.scale * 100.0))
		if scalePct < 10 {
			scalePct = 10
		}
		minFillPct := int(math.Round(sim.minFill * 100.0))

		// Alto: las filas repetidas en cada página (Print_Titles) no deben consumir la página.
		pageHIn := 8.5 - 2.0*marginBody
		if orientation == "portrait" {
			pageHIn = 11.0 - 2.0*marginBody
		}
		titulos := detectarTitulosRepetidos(f, sheet)
		titlesScaledIn := 0.0
		notaTitulos := ""
		if titulos.found {
			titlesScaledIn = alturaFilasPulgadas(f, sheet, titulos.rowStart, titulos.rowEnd) * sim.scale
			if titlesScaledIn > maxTitlesPageShare*pageHIn {
				if rmErr := quitarTitulosFilasRepetidas(f, sheet, titulos); rmErr == nil {
					notaTitulos = fmt.Sprintf(", filas repetidas 1-%d desactivadas por ocupar %d%% del alto de página", titulos.rowEnd, int(math.Round(titlesScaledIn/pageHIn*100)))
					titlesScaledIn = 0
				}
			}
		}
		lastRow := 1
		if dims, dErr := f.GetSheetDimension(sheet); dErr == nil && dims != "" {
			parts := strings.Split(dims, ":")
			end := parts[len(parts)-1]
			if _, rowN, cErr := excelize.CellNameToCoordinates(end); cErr == nil && rowN > lastRow {
				lastRow = rowN
			}
		}
		pagesTall, tallestRowIn := estimarPaginasAlto(f, sheet, 1, lastRow, sim.scale, pageHIn, titlesScaledIn)
		if tallestRowIn > pageHIn-titlesScaledIn {
			alertas = append(alertas, fmt.Sprintf("hay una fila más alta que la página en %s (Excel no puede partir filas)", sheet))
		}

		if sim.scale < warnManualScale {
			alertas = append(alertas, fmt.Sprintf("escala baja en %s (~%d%%)", sheet, scalePct))
		}
		if sim.actualPages > 1 && sim.minFill < 0.62 {
			alertas = append(alertas, fmt.Sprintf("página estrecha en %s (~%d%% de hoja Carta por columna ancha indivisible)", sheet, minFillPct))
		}

		if sim.actualPages > 1 {
			resumenHojas = append(resumenHojas, fmt.Sprintf("%s: %d págs. ancho × ~%d de alto (escala ~%d%%, llenado mín. ~%d%%%s)", sheet, sheetFitWidth, pagesTall, scalePct, minFillPct, notaTitulos))
		} else {
			resumenHojas = append(resumenHojas, fmt.Sprintf("%s: 1 pág. ancho × ~%d de alto (escala ~%d%%%s)", sheet, pagesTall, scalePct, notaTitulos))
		}

		if err := f.SetSheetProps(sheet, &excelize.SheetPropsOptions{
			FitToPage: &fitToPage,
		}); err != nil {
			return jsError(fmt.Sprintf("error al activar ajuste de página en la hoja %q: %v", sheet, err))
		}

		if err := f.SetPageLayout(sheet, &excelize.PageLayoutOptions{
			Size:        &paperSize,
			Orientation: &orientation,
			FitToWidth:  &sheetFitWidth,
			FitToHeight: &fitToHeight,
			PageOrder:   &pageOrder,
		}); err != nil {
			return jsError(fmt.Sprintf("error al configurar diseño de página en la hoja %q: %v", sheet, err))
		}

		if err := f.SetPageMargins(sheet, &excelize.PageLayoutMarginsOptions{
			Left:   &marginBody,
			Right:  &marginBody,
			Top:    &marginBody,
			Bottom: &marginBody,
			Header: &marginHF,
			Footer: &marginHF,
		}); err != nil {
			return jsError(fmt.Sprintf("error al configurar márgenes en la hoja %q: %v", sheet, err))
		}

		if err := f.SetSheetView(sheet, 0, &excelize.ViewOptions{
			View: &viewMode,
		}); err != nil {
			return jsError(fmt.Sprintf("error al activar vista de salto de página en la hoja %q: %v", sheet, err))
		}
	}

	buf, err := f.WriteToBuffer()
	if err != nil {
		return jsError(fmt.Sprintf("error al generar el archivo .xlsx modificado: %v", err))
	}

	outBytes := buf.Bytes()
	jsOut := js.Global().Get("Uint8Array").New(len(outBytes))
	js.CopyBytesToJS(jsOut, outBytes)

	jsOut.Set("resumen", strings.Join(resumenHojas, " · "))
	if len(alertas) > 0 {
		jsOut.Set("alertaLegibilidad", "Aviso de formato: "+strings.Join(alertas, "; ")+". Recomendación: usa «Automático inteligente» en orientación Horizontal para equilibrar páginas.")
	} else {
		jsOut.Set("alertaLegibilidad", "")
	}

	return jsOut
}

func main() {
	js.Global().Set("formatearExcelGo", js.FuncOf(formatearExcelGo))
	select {}
}
