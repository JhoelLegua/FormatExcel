//go:build js && wasm

package main

import (
	"bytes"
	"fmt"
	"math"
	"runtime"
	"strings"
	"syscall/js"

	"github.com/xuri/excelize/v2"
)

const (
	// Escala mínima objetivo en modo automático (80% mantiene fuentes de 10pt en >= 8pt impresos).
	minAutoLegibleScale = 0.80
	// Umbral por debajo del cual se advierte pérdida de legibilidad cuando el usuario fuerza modo manual.
	warnManualScale = 0.72
)

func jsError(msg string) map[string]any {
	return map[string]any{
		"error": msg,
	}
}

// estimarAnchoHojaPulgadas calcula el ancho horizontal real ocupado por las columnas con datos
// usando la métrica interna de Excel (~ (7 * anchoCaracteres + 5) / 96 pulgadas por columna).
func estimarAnchoHojaPulgadas(f *excelize.File, sheet string) float64 {
	maxCol := 0

	rows, err := f.Rows(sheet)
	if err == nil {
		scannedNonEmptyRows := 0
		for rows.Next() {
			cols, colErr := rows.Columns()
			if colErr != nil {
				continue
			}
			// Buscar la última celda con contenido real en la fila.
			rowLastCol := 0
			for idx := len(cols) - 1; idx >= 0; idx-- {
				if strings.TrimSpace(cols[idx]) != "" {
					rowLastCol = idx + 1
					break
				}
			}
			if rowLastCol > maxCol {
				maxCol = rowLastCol
			}
			if rowLastCol > 0 {
				scannedNonEmptyRows++
				// Escanear hasta 300 filas con datos basta para detectar todas las columnas de una tabla
				// sin penalizar memoria ni CPU en archivos muy largos.
				if scannedNonEmptyRows >= 300 {
					break
				}
			}
		}
		_ = rows.Close()
	}

	if maxCol <= 0 {
		maxCol = 1
	}

	totalPixels := 0.0
	for c := 1; c <= maxCol; c++ {
		colName, err := excelize.ColumnNumberToName(c)
		if err != nil {
			continue
		}
		w, err := f.GetColWidth(sheet, colName)
		if err != nil || w <= 0 {
			w = 8.43 // Ancho estándar por defecto en Excel
		}
		totalPixels += (7.0*w + 5.0)
	}

	return totalPixels / 96.0
}

// calcularPaginasYEscala determina cuántas hojas Carta de ancho usar (si requestedWidth == 0 es automático)
// y qué porcentaje de escala aproximado aplicará Excel tanto al ancho como al alto de las filas.
func calcularPaginasYEscala(contentWidthIn float64, orientation string, marginLeftRightIn float64, requestedWidth int) (pagesWide int, estimatedScalePct int) {
	paperWidthIn := 11.0 // Carta Horizontal (11.0" x 8.5")
	if orientation == "portrait" {
		paperWidthIn = 8.5 // Carta Vertical (8.5" x 11.0")
	}

	printableWidthIn := paperWidthIn - (2.0 * marginLeftRightIn)
	if printableWidthIn <= 1.0 {
		printableWidthIn = paperWidthIn
	}

	if contentWidthIn <= 0.1 {
		if requestedWidth >= 1 {
			return requestedWidth, 100
		}
		return 1, 100
	}

	if requestedWidth <= 0 {
		// Modo Automático Legible:
		// Elegir la menor cantidad de páginas de ancho tal que la escala horizontal y vertical
		// nunca baje de minAutoLegibleScale (80%), evitando además columnas huérfanas sueltas.
		maxContentPerPageAtMinScale := printableWidthIn / minAutoLegibleScale
		pagesWide = int(math.Ceil(contentWidthIn / maxContentPerPageAtMinScale))
		if pagesWide < 1 {
			pagesWide = 1
		}
		if pagesWide > 15 {
			pagesWide = 15
		}
	} else {
		pagesWide = requestedWidth
	}

	rawScale := (float64(pagesWide) * printableWidthIn) / contentWidthIn
	if rawScale > 1.0 {
		// Excel con FitToPage nunca agranda por encima del 100%, mantiene tamaño natural 100%.
		rawScale = 1.0
	}
	estimatedScalePct = int(math.Round(rawScale * 100.0))
	if estimatedScalePct < 10 {
		estimatedScalePct = 10
	}

	return pagesWide, estimatedScalePct
}

// formatearExcelGo recibe desde JavaScript:
//   - args[0]: Uint8Array con los bytes del archivo .xlsx original
//   - args[1]: int con la cantidad de hojas de ancho (0 = Automático legible por hoja, 1..10 = Manual)
//   - args[2]: string con la orientación ("landscape" o "portrait")
//
// Devuelve un Uint8Array con el archivo .xlsx formateado (con propiedades informativas .resumen y .alertaLegibilidad),
// o un objeto { error: "..." } si ocurre algún fallo.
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

	// requestedWidth == 0 activa el cálculo automático legible por cada pestaña.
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

	f, err := excelize.OpenReader(bytes.NewReader(inputBytes))
	if err != nil {
		return jsError(fmt.Sprintf("no se pudo abrir el archivo .xlsx (verifique que no esté dañado ni protegido con contraseña): %v", err))
	}
	defer func() {
		_ = f.Close()
	}()

	inputBytes = nil

	sheets := f.GetSheetList()
	if len(sheets) == 0 {
		return jsError("el documento no contiene hojas de cálculo visibles para formatear")
	}

	fitToPage := true
	paperSize := 1   // 1 = Tamaño Carta (US Letter 8.5" x 11")
	fitToHeight := 0 // 0 = Alto automático hacia abajo (sin aplastar filas)
	pageOrder := "overThenDown"
	marginBody := 0.2 // ~0.5 cm
	marginHF := 0.1   // Encabezado y pie de página
	viewMode := "pageBreakPreview"

	resumenHojas := make([]string, 0, len(sheets))
	hojasBajaEscala := make([]string, 0)

	for _, sheet := range sheets {
		contentWidthIn := estimarAnchoHojaPulgadas(f, sheet)
		sheetFitWidth, scalePct := calcularPaginasYEscala(contentWidthIn, orientation, marginBody, requestedWidth)

		if float64(scalePct)/100.0 < warnManualScale {
			hojasBajaEscala = append(hojasBajaEscala, fmt.Sprintf("%s (~%d%%)", sheet, scalePct))
		}

		resumenHojas = append(resumenHojas, fmt.Sprintf("%s: %d pág. ancho (escala ~%d%%)", sheet, sheetFitWidth, scalePct))

		// 3.1 Activar ajuste de página.
		if err := f.SetSheetProps(sheet, &excelize.SheetPropsOptions{
			FitToPage: &fitToPage,
		}); err != nil {
			return jsError(fmt.Sprintf("error al activar ajuste de página en la hoja %q: %v", sheet, err))
		}

		// 3.2 Configurar tamaño Carta, orientación, escala en mosaico y orden "overThenDown".
		if err := f.SetPageLayout(sheet, &excelize.PageLayoutOptions{
			Size:        &paperSize,
			Orientation: &orientation,
			FitToWidth:  &sheetFitWidth,
			FitToHeight: &fitToHeight,
			PageOrder:   &pageOrder,
		}); err != nil {
			return jsError(fmt.Sprintf("error al configurar diseño de página en la hoja %q: %v", sheet, err))
		}

		// 3.3 Configurar márgenes estrechos (0.2" cuerpo, 0.1" encabezado/pie).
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

		// 3.4 Activar vista previa de salto de página (líneas azules al abrir en Excel).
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

	// Adjuntar metadatos de diagnóstico sin alterar el tipo Uint8Array devuelto.
	jsOut.Set("resumen", strings.Join(resumenHojas, " · "))
	if len(hojasBajaEscala) > 0 {
		jsOut.Set("alertaLegibilidad", fmt.Sprintf(
			"Atención de legibilidad: el ancho manual redujo la letra por debajo del 72%% en %s. Usa «Automático (Legible)» o aumenta las hojas de ancho para leer mejor.",
			strings.Join(hojasBajaEscala, ", "),
		))
	} else {
		jsOut.Set("alertaLegibilidad", "")
	}

	return jsOut
}

func main() {
	js.Global().Set("formatearExcelGo", js.FuncOf(formatearExcelGo))
	select {}
}
