//go:build js && wasm

package main

import (
	"bytes"
	"fmt"
	"runtime"
	"strings"
	"syscall/js"

	"github.com/xuri/excelize/v2"
)

func jsError(msg string) map[string]any {
	return map[string]any{
		"error": msg,
	}
}

// formatearExcelGo recibe desde JavaScript:
//   - args[0]: Uint8Array con los bytes del archivo .xlsx original
//   - args[1]: int con la cantidad de hojas de ancho (1..10)
//   - args[2]: string con la orientación ("landscape" o "portrait")
//
// Devuelve un Uint8Array con el archivo .xlsx formateado, o un objeto { error: "..." }.
func formatearExcelGo(_ js.Value, args []js.Value) (result any) {
	defer func() {
		if r := recover(); r != nil {
			result = jsError(fmt.Sprintf("error interno inesperado en motor WASM: %v", r))
		}
		// Liberar memoria temporal tras cada archivo para equipos con poca RAM.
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

	fitToWidth := args[1].Int()
	if fitToWidth < 1 {
		fitToWidth = 1
	} else if fitToWidth > 10 {
		fitToWidth = 10
	}

	orientation := strings.ToLower(strings.TrimSpace(args[2].String()))
	if orientation != "landscape" && orientation != "portrait" {
		orientation = "landscape"
	}

	// Copiar los bytes desde JavaScript hacia la memoria de Go.
	inputBytes := make([]byte, byteLen)
	copied := js.CopyBytesToGo(inputBytes, jsBytes)
	if copied != byteLen {
		return jsError("no se pudieron copiar todos los bytes del archivo a memoria WASM")
	}

	// 1. Abrir el libro en memoria y asegurar liberación de recursos.
	f, err := excelize.OpenReader(bytes.NewReader(inputBytes))
	if err != nil {
		return jsError(fmt.Sprintf("no se pudo abrir el archivo .xlsx (verifique que no esté dañado ni protegido con contraseña): %v", err))
	}
	defer func() {
		_ = f.Close()
	}()

	// Liberar referencia al slice de entrada una vez parseado el libro.
	inputBytes = nil

	// 2. Recorrer todas las hojas/pestañas inferiores del documento.
	sheets := f.GetSheetList()
	if len(sheets) == 0 {
		return jsError("el documento no contiene hojas de cálculo visibles para formatear")
	}

	// Parámetros de impresión reutilizables en todas las hojas.
	fitToPage := true
	paperSize := 1 // 1 = Tamaño Carta (US Letter 8.5 x 11 in)
	fitToHeight := 0 // 0 = Automático hacia abajo para mantener legibilidad
	pageOrder := "overThenDown"
	marginBody := 0.2 // ~0.5 cm
	marginHF := 0.1   // Encabezado y pie de página
	viewMode := "pageBreakPreview"

	for _, sheet := range sheets {
		// 3.1 Activar ajuste de página (reemplazo moderno en excelize v2.7+ de SetSheetPrOptions + FitToPage).
		if err := f.SetSheetProps(sheet, &excelize.SheetPropsOptions{
			FitToPage: &fitToPage,
		}); err != nil {
			return jsError(fmt.Sprintf("error al activar ajuste de página en la hoja %q: %v", sheet, err))
		}

		// 3.2 Configurar tamaño Carta, orientación, escala en mosaico y orden "overThenDown".
		if err := f.SetPageLayout(sheet, &excelize.PageLayoutOptions{
			Size:        &paperSize,
			Orientation: &orientation,
			FitToWidth:  &fitToWidth,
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

	// 4. Serializar el libro modificado en memoria y devolverlo como Uint8Array.
	buf, err := f.WriteToBuffer()
	if err != nil {
		return jsError(fmt.Sprintf("error al generar el archivo .xlsx modificado: %v", err))
	}

	outBytes := buf.Bytes()
	jsOut := js.Global().Get("Uint8Array").New(len(outBytes))
	js.CopyBytesToJS(jsOut, outBytes)

	return jsOut
}

func main() {
	js.Global().Set("formatearExcelGo", js.FuncOf(formatearExcelGo))
	// Mantener viva la instancia de Go WebAssembly para atender llamadas desde el navegador.
	select {}
}
