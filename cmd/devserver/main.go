package main

import (
	"fmt"
	"log"
	"mime"
	"net/http"
	"os"
)

func noCacheMiddleware(next http.Handler) http.Handler {
	return http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Cache-Control", "no-store, no-cache, must-revalidate")
		w.Header().Set("Pragma", "no-cache")
		w.Header().Set("Expires", "0")
		next.ServeHTTP(w, r)
	})
}

func main() {
	_ = mime.AddExtensionType(".wasm", "application/wasm")
	_ = mime.AddExtensionType(".js", "application/javascript")

	port := os.Getenv("PORT")
	if port == "" {
		port = "8080"
	}

	distDir := "./dist"
	if _, err := os.Stat(distDir); os.IsNotExist(err) {
		log.Fatalf("El directorio %s no existe. Ejecuta el servicio mediante 'air' para compilar dist/.", distDir)
	}

	fs := http.FileServer(http.Dir(distDir))
	mux := http.NewServeMux()
	mux.Handle("/", noCacheMiddleware(fs))

	addr := ":" + port
	fmt.Printf("\n========================================================\n")
	fmt.Printf("  Formateador Excel WASM (Dev Server con Air)\n")
	fmt.Printf("  URL local: http://localhost:%s\n", port)
	fmt.Printf("  Sirviendo: %s (sin caché para recarga rápida)\n", distDir)
	fmt.Printf("========================================================\n\n")

	if err := http.ListenAndServe(addr, mux); err != nil {
		log.Fatalf("Error en servidor HTTP: %v", err)
	}
}
