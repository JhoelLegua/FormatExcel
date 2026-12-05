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
	// Piso de escala en modo automático.
	minAutoScale = 68
	// Las páginas se llenan hasta este porcentaje de su capacidad teórica para absorber
	// diferencias de redondeo de Excel y evitar que aparezca una página automática extra.
	fillTarget = 0.97
	// Estiramiento de filas por debajo de este factor se considera innecesario (páginas ya parejas).
	rowStretchTolerance = 1.04
	// Máximo de filas analizadas para igualar el alto (hojas enormes usan saltos automáticos de Excel).
	maxRowsForUniformHeight = 5000
	// Estiramiento a partir del cual se avisa de posible deformación visual.
	warnStretch = 1.35
)

var (
	reRowBreaksBlock = regexp.MustCompile(`(?s)<rowBreaks\b[^>]*>.*?</rowBreaks>`)
	reRowBreaksSelf  = regexp.MustCompile(`<rowBreaks\b[^>]*/>`)
	reColBreaksBlock = regexp.MustCompile(`(?s)<colBreaks\b[^>]*>.*?</colBreaks>`)
	reColBreaksSelf  = regexp.MustCompile(`<colBreaks\b[^>]*/>`)
)

func jsError(msg string) map[string]any {
	return map[string]any{"error": msg}
}

// limpiarSaltosManualesXLSX elimina <colBreaks> y <rowBreaks> heredados de las hojas.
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

// areaImpresion representa el rango _xlnm.Print_Area de una hoja.
type areaImpresion struct {
	ok             bool
	c1, c2, r1, r2 int
}

func detectarAreaImpresion(f *excelize.File, sheet string) areaImpresion {
	for _, dn := range f.GetDefinedName() {
		if dn.Name != "_xlnm.Print_Area" {
			continue
		}
		ref := strings.TrimPrefix(strings.TrimSpace(dn.RefersTo), "=")
		matches := strings.EqualFold(dn.Scope, sheet)
		if bang := strings.LastIndex(ref, "!"); bang != -1 {
			sheetPart := strings.ReplaceAll(strings.Trim(ref[:bang], "'"), "''", "'")
			matches = strings.EqualFold(sheetPart, sheet)
			ref = ref[bang+1:]
		}
		if !matches {
			continue
		}
		if comma := strings.Index(ref, ","); comma != -1 {
			ref = ref[:comma]
		}
		parts := strings.Split(strings.ReplaceAll(ref, "$", ""), ":")
		if len(parts) != 2 {
			continue
		}
		c1, r1, e1 := excelize.CellNameToCoordinates(parts[0])
		c2, r2, e2 := excelize.CellNameToCoordinates(parts[1])
		if e1 == nil && e2 == nil && c1 > 0 && c2 >= c1 && r2 >= r1 {
			return areaImpresion{ok: true, c1: c1, c2: c2, r1: r1, r2: r2}
		}
	}
	return areaImpresion{}
}

// eje es un elemento (columna o fila) con su tamaño en pulgadas a escala 100%.
type eje struct {
	idx  int
	size float64
}

func obtenerColumnas(f *excelize.File, sheet string, area areaImpresion) []eje {
	firstCol, lastCol := 1, 0
	if area.ok {
		firstCol, lastCol = area.c1, area.c2
	} else {
		if rows, err := f.Rows(sheet); err == nil {
			scanned := 0
			for rows.Next() {
				cols, colErr := rows.Columns()
				if colErr != nil {
					continue
				}
				rowLast := 0
				for i := len(cols) - 1; i >= 0; i-- {
					if strings.TrimSpace(cols[i]) != "" {
						rowLast = i + 1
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
		if merges, err := f.GetMergeCells(sheet); err == nil {
			for _, mc := range merges {
				if c := extraerColumnaDeRef(mc.GetEndAxis()); c > lastCol {
					lastCol = c
				}
			}
		}
		if lastCol <= 0 {
			lastCol = 1
		}
	}

	items := make([]eje, 0, lastCol-firstCol+1)
	for c := firstCol; c <= lastCol; c++ {
		name, err := excelize.ColumnNumberToName(c)
		if err != nil {
			continue
		}
		if vis, vErr := f.GetColVisible(sheet, name); vErr == nil && !vis {
			continue
		}
		w, err := f.GetColWidth(sheet, name)
		if err != nil || w <= 0 {
			w = 8.43
		}
		items = append(items, eje{idx: c, size: (7.0*w + 5.0) / 96.0})
	}
	if len(items) == 0 {
		items = append(items, eje{idx: 1, size: 0.67})
	}
	return items
}

func obtenerFilas(f *excelize.File, sheet string, area areaImpresion) []eje {
	r1, r2 := 1, 1
	if area.ok {
		r1, r2 = area.r1, area.r2
	} else if dims, err := f.GetSheetDimension(sheet); err == nil && dims != "" {
		parts := strings.Split(dims, ":")
		if _, r, cErr := excelize.CellNameToCoordinates(parts[len(parts)-1]); cErr == nil && r > r2 {
			r2 = r
		}
	}
	if r2-r1+1 > maxRowsForUniformHeight {
		return nil
	}
	items := make([]eje, 0, r2-r1+1)
	for r := r1; r <= r2; r++ {
		if vis, err := f.GetRowVisible(sheet, r); err == nil && !vis {
			continue
		}
		h, err := f.GetRowHeight(sheet, r)
		if err != nil || h <= 0 {
			h = 15
		}
		items = append(items, eje{idx: r, size: h / 72.0})
	}
	return items
}

// agrupar reparte los elementos de izquierda a derecha (o arriba a abajo) sin partirlos,
// como lo hace Excel, con un máximo de "target" pulgadas por página.
func agrupar(items []eje, target float64) [][]int {
	groups := make([][]int, 0, 8)
	var cur []int
	sum := 0.0
	for i, it := range items {
		if len(cur) > 0 && sum+it.size > target+1e-9 {
			groups = append(groups, cur)
			cur = nil
			sum = 0
		}
		cur = append(cur, i)
		sum += it.size
	}
	if len(cur) > 0 {
		groups = append(groups, cur)
	}
	return groups
}

func sumaGrupo(items []eje, g []int) float64 {
	s := 0.0
	for _, i := range g {
		s += items[i].size
	}
	return s
}

// estiramientoMax devuelve el mayor factor necesario para que todas las páginas salvo la última
// lleguen exactamente al tamaño objetivo.
func estiramientoMax(items []eje, groups [][]int, target float64) float64 {
	maxSt := 1.0
	for gi := 0; gi < len(groups)-1; gi++ {
		s := sumaGrupo(items, groups[gi])
		if s <= 0 {
			continue
		}
		if st := target / s; st > maxSt {
			maxSt = st
		}
	}
	return maxSt
}

// plan es la configuración elegida para una hoja.
type plan struct {
	scale       int
	colGroups   [][]int
	rowGroups   [][]int
	colStretch  float64
	rowStretch  float64
	manualRows  bool
	colTarget   float64
	rowTarget   float64
	tallestRow  float64 // pulgadas ya escaladas
	pageHScaled float64
}

// particionBalanceada reparte los elementos en exactamente G grupos contiguos, todos <= target,
// maximizando el tamaño mínimo de los G-1 primeros (el último grupo puede quedar con residuo).
// Así cada página se acerca al máximo a su tamaño ideal con el menor estiramiento posible.
func particionBalanceada(items []eje, target float64, G int) [][]int {
	n := len(items)
	if G > n {
		G = n
	}
	if G <= 1 || n == 0 {
		all := make([]int, n)
		for i := range all {
			all[i] = i
		}
		return [][]int{all}
	}
	P := make([]float64, n+1)
	for i, it := range items {
		P[i+1] = P[i] + math.Min(it.size, target)
	}

	// intento reconstruye la partición si es posible con tamaño mínimo L en los G-1 primeros grupos.
	intento := func(L float64, wantParents bool) ([][]int32, bool) {
		prev := make([]bool, n+1)
		prev[0] = true
		var parents [][]int32
		if wantParents {
			parents = make([][]int32, G+1)
		}
		for g := 1; g <= G; g++ {
			lower := L
			if g == G {
				lower = 1e-9
			}
			lastR := make([]int, n+1)
			last := -1
			for i := 0; i <= n; i++ {
				if prev[i] {
					last = i
				}
				lastR[i] = last
			}
			cur := make([]bool, n+1)
			var par []int32
			if wantParents {
				par = make([]int32, n+1)
			}
			lo, hi := 0, -1
			for j := 1; j <= n; j++ {
				for lo < j && P[j]-P[lo] > target+1e-9 {
					lo++
				}
				for hi+1 < j && P[j]-P[hi+1] >= lower-1e-12 {
					hi++
				}
				if hi >= 0 {
					if c := lastR[hi]; c >= lo && c >= 0 {
						cur[j] = true
						if wantParents {
							par[j] = int32(c)
						}
					}
				}
			}
			if wantParents {
				parents[g] = par
			}
			prev = cur
		}
		return parents, prev[n]
	}

	if _, ok := intento(0, false); !ok {
		return agrupar(items, target)
	}
	loL, hiL := 0.0, target
	for it := 0; it < 14; it++ {
		mid := (loL + hiL) / 2
		if _, ok := intento(mid, false); ok {
			loL = mid
		} else {
			hiL = mid
		}
	}
	parents, ok := intento(loL, true)
	if !ok {
		return agrupar(items, target)
	}
	groups := make([][]int, G)
	j := n
	for g := G; g >= 1; g-- {
		i := int(parents[g][j])
		grp := make([]int, 0, j-i)
		for k := i; k < j; k++ {
			grp = append(grp, k)
		}
		groups[g-1] = grp
		j = i
	}
	return groups
}

func evaluarEscala(cols, rows []eje, printW, printH float64, scale int) plan {
	s := float64(scale) / 100.0
	colTarget := (printW / s) * fillTarget
	rowTarget := (printH / s) * fillTarget
	p := plan{scale: scale, colTarget: colTarget, rowTarget: rowTarget, colStretch: 1, rowStretch: 1}
	p.colGroups = particionBalanceada(cols, colTarget, len(agrupar(cols, colTarget)))
	p.colStretch = estiramientoMax(cols, p.colGroups, colTarget)
	if len(rows) > 0 {
		p.rowGroups = particionBalanceada(rows, rowTarget, len(agrupar(rows, rowTarget)))
		p.rowStretch = estiramientoMax(rows, p.rowGroups, rowTarget)
		for _, r := range rows {
			if r.size*s > p.tallestRow {
				p.tallestRow = r.size * s
			}
		}
	}
	p.pageHScaled = printH
	return p
}

// elegirPlan busca la escala (entera, como Excel) que deja todas las páginas del mismo tamaño
// con la menor deformación de columnas y filas.
func elegirPlan(cols, rows []eje, printW, printH float64, requestedK int) plan {
	if requestedK > 0 {
		// Manual: la mayor escala con la que todo entra en requestedK páginas de ancho.
		for scale := 100; scale >= 10; scale-- {
			p := evaluarEscala(cols, rows, printW, printH, scale)
			if len(p.colGroups) <= requestedK {
				return p
			}
		}
		return evaluarEscala(cols, rows, printW, printH, 10)
	}

	best := evaluarEscala(cols, rows, printW, printH, 100)
	bestCost := math.MaxFloat64
	for scale := 100; scale >= minAutoScale; scale-- {
		p := evaluarEscala(cols, rows, printW, printH, scale)
		rowSt := p.rowStretch
		if rowSt <= rowStretchTolerance {
			rowSt = 1.0
		}
		cost := math.Max(p.colStretch, rowSt) + 0.003*float64(100-scale)
		if cost < bestCost {
			bestCost = cost
			best = p
		}
	}
	return best
}

// aplicarEstiramiento iguala el tamaño de las páginas ajustando proporcionalmente columnas/filas de
// cada página (excepto la última, que queda con el sobrante) e inserta los saltos manuales exactos.
func aplicarPlan(f *excelize.File, sheet string, cols, rows []eje, p *plan) error {
	for gi := 0; gi < len(p.colGroups); gi++ {
		g := p.colGroups[gi]
		if gi < len(p.colGroups)-1 {
			sum := sumaGrupo(cols, g)
			factor := 1.0
			if sum > 0 {
				factor = p.colTarget / sum
			}
			if factor > 1.005 {
				for _, i := range g {
					name, err := excelize.ColumnNumberToName(cols[i].idx)
					if err != nil {
						continue
					}
					chars := (cols[i].size*factor*96.0 - 5.0) / 7.0
					if chars > 255 {
						chars = 255
					}
					if err := f.SetColWidth(sheet, name, name, chars); err != nil {
						return err
					}
				}
			}
		}
		if gi > 0 {
			name, _ := excelize.ColumnNumberToName(cols[g[0]].idx)
			if err := f.InsertPageBreak(sheet, name+"1"); err != nil {
				return err
			}
		}
	}

	if p.manualRows && len(p.rowGroups) > 0 {
		for gi := 0; gi < len(p.rowGroups); gi++ {
			g := p.rowGroups[gi]
			if gi < len(p.rowGroups)-1 {
				sum := sumaGrupo(rows, g)
				factor := 1.0
				if sum > 0 {
					factor = p.rowTarget / sum
				}
				if factor > 1.005 {
					for _, i := range g {
						newH := math.Min(rows[i].size*72.0*factor, 409.0) // límite de Excel por fila
						if newH <= rows[i].size*72.0 {
							continue
						}
						if err := f.SetRowHeight(sheet, rows[i].idx, newH); err != nil {
							return err
						}
					}
				}
			}
			if gi > 0 {
				if err := f.InsertPageBreak(sheet, fmt.Sprintf("A%d", rows[g[0]].idx)); err != nil {
					return err
				}
			}
		}
	}
	return nil
}

// quitarFilasRepetidas elimina Print_Titles de filas (conserva columnas repetidas si las hay).
func quitarFilasRepetidas(f *excelize.File, sheet string) string {
	colsPart := ""
	found := false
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
			var n int
			if _, err := fmt.Sscanf(bounds[0], "%d", &n); err == nil {
				found = true
				continue
			}
			colsPart = "'" + strings.ReplaceAll(sheet, "'", "''") + "'!$" + bounds[0] + ":$" + bounds[1]
		}
	}
	if !found {
		return ""
	}
	if err := f.DeleteDefinedName(&excelize.DefinedName{Name: "_xlnm.Print_Titles", Scope: sheet}); err != nil {
		return ""
	}
	if colsPart != "" {
		_ = f.SetDefinedName(&excelize.DefinedName{Name: "_xlnm.Print_Titles", RefersTo: colsPart, Scope: sheet})
	}
	return "filas repetidas desactivadas"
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
	if js.CopyBytesToGo(inputBytes, jsBytes) != byteLen {
		return jsError("no se pudieron copiar todos los bytes del archivo a memoria WASM")
	}

	cleanedBytes := limpiarSaltosManualesXLSX(inputBytes)
	inputBytes = nil

	f, err := excelize.OpenReader(bytes.NewReader(cleanedBytes))
	if err != nil {
		return jsError(fmt.Sprintf("no se pudo abrir el archivo .xlsx (verifique que no esté dañado ni protegido con contraseña): %v", err))
	}
	defer func() { _ = f.Close() }()
	cleanedBytes = nil

	sheets := f.GetSheetList()
	if len(sheets) == 0 {
		return jsError("el documento no contiene hojas de cálculo visibles para formatear")
	}

	fitToPage := false // escala fija + saltos manuales exactos (garantiza páginas del mismo tamaño)
	paperSize := 1     // Carta
	pageOrder := "overThenDown"
	marginBody := 0.2
	marginHF := 0.1
	viewMode := "pageBreakPreview"

	paperW, paperH := 11.0, 8.5
	if orientation == "portrait" {
		paperW, paperH = 8.5, 11.0
	}
	printW := paperW - 2.0*marginBody
	printH := paperH - 2.0*marginBody

	resumenHojas := make([]string, 0, len(sheets))
	alertas := make([]string, 0)

	for _, sheet := range sheets {
		nota := quitarFilasRepetidas(f, sheet)

		area := detectarAreaImpresion(f, sheet)
		cols := obtenerColumnas(f, sheet, area)
		rows := obtenerFilas(f, sheet, area)

		p := elegirPlan(cols, rows, printW, printH, requestedWidth)
		p.manualRows = len(rows) > 0 && p.rowStretch > rowStretchTolerance

		if err := aplicarPlan(f, sheet, cols, rows, &p); err != nil {
			return jsError(fmt.Sprintf("error al igualar el tamaño de páginas en la hoja %q: %v", sheet, err))
		}

		adjustTo := uint(p.scale)
		if err := f.SetSheetProps(sheet, &excelize.SheetPropsOptions{FitToPage: &fitToPage}); err != nil {
			return jsError(fmt.Sprintf("error al configurar escala en la hoja %q: %v", sheet, err))
		}
		if err := f.SetPageLayout(sheet, &excelize.PageLayoutOptions{
			Size:        &paperSize,
			Orientation: &orientation,
			AdjustTo:    &adjustTo,
			PageOrder:   &pageOrder,
		}); err != nil {
			return jsError(fmt.Sprintf("error al configurar diseño de página en la hoja %q: %v", sheet, err))
		}
		if err := f.SetPageMargins(sheet, &excelize.PageLayoutMarginsOptions{
			Left: &marginBody, Right: &marginBody, Top: &marginBody, Bottom: &marginBody,
			Header: &marginHF, Footer: &marginHF,
		}); err != nil {
			return jsError(fmt.Sprintf("error al configurar márgenes en la hoja %q: %v", sheet, err))
		}
		if err := f.SetSheetView(sheet, 0, &excelize.ViewOptions{View: &viewMode}); err != nil {
			return jsError(fmt.Sprintf("error al activar vista de salto de página en la hoja %q: %v", sheet, err))
		}

		pagesW := len(p.colGroups)
		pagesH := len(p.rowGroups)
		if pagesH == 0 {
			pagesH = 1
		}
		detalle := fmt.Sprintf("%s: %d × %d págs. (escala %d%%", sheet, pagesW, pagesH, p.scale)
		if p.colStretch > 1.005 {
			detalle += fmt.Sprintf(", columnas +%d%%", int(math.Round((p.colStretch-1)*100)))
		}
		if p.manualRows {
			detalle += fmt.Sprintf(", filas +%d%%", int(math.Round((p.rowStretch-1)*100)))
		}
		if nota != "" {
			detalle += ", " + nota
		}
		resumenHojas = append(resumenHojas, detalle+")")

		if requestedWidth > 0 && p.scale < minAutoScale {
			alertas = append(alertas, fmt.Sprintf("escala baja en %s (%d%%)", sheet, p.scale))
		}
		if p.colStretch > warnStretch || (p.manualRows && p.rowStretch > warnStretch) {
			alertas = append(alertas, fmt.Sprintf("%s requirió ensanchar mucho columnas/filas para igualar páginas", sheet))
		}
		if p.tallestRow > printH {
			alertas = append(alertas, fmt.Sprintf("hay una fila más alta que la página en %s (Excel no puede partir filas)", sheet))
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
		jsOut.Set("alertaLegibilidad", "Aviso de formato: "+strings.Join(alertas, "; ")+".")
	} else {
		jsOut.Set("alertaLegibilidad", "")
	}
	return jsOut
}

func main() {
	js.Global().Set("formatearExcelGo", js.FuncOf(formatearExcelGo))
	select {}
}
