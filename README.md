# Formateador de Excel (.xlsx) a Mosaico Carta (Go + WebAssembly)

Aplicación web estática 100% privada (sin servidor backend) que formatea lotes de hasta **5 archivos `.xlsx`** en el navegador del usuario para impresión en mosaico tamaño **Carta**, aplicando márgenes estrechos, orden de páginas hacia la derecha y luego abajo (`overThenDown`), y vista previa de salto de página (`pageBreakPreview`) en **todas las pestañas** de cada documento.

---

## Puesta en producción en 3 únicos pasos

### 1. Subir los archivos a GitHub
Crea un repositorio nuevo en GitHub y sube todos los archivos de este proyecto a la rama **`main`**:

```bash
git init
git add .
git commit -m "feat: inicializa formateador Excel a Carta con Go WASM"
git branch -M main
git remote add origin https://github.com/JhoelLegua/FormatExcel.git
git push -u origin main
```

### 2. Activar GitHub Pages con GitHub Actions
En tu repositorio de GitHub (`https://github.com/JhoelLegua/FormatExcel`):
1. Ve a **Settings** > **Pages** (en el menú lateral izquierdo).
2. En la sección **Build and deployment** > **Source**, selecciona **`GitHub Actions`**.
3. Si el primer push ocurrió antes de activar esta opción, entra a la pestaña **Actions**, abre el flujo **Build Go WASM & Deploy to GitHub Pages** y pulsa **Re-run all jobs** (en los siguientes `git push` a `main` el despliegue será 100% automático).

### 3. Compartir el enlace generado
Una vez finalizado el workflow en verde (tarda ~1 minuto), copia el enlace público publicado por GitHub Pages:

```text
https://jhoellegua.github.io/FormatExcel/
```

Compártelo con tus usuarios: podrán arrastrar sus archivos `.xlsx`, elegir cuántas hojas de ancho desean y recibir automáticamente sus documentos listos con el sufijo `_CARTA.xlsx` sin instalar nada y sin enviar datos fuera de su computadora.

---

## Desarrollo local con `air` (Live Reload)

Para levantar el entorno local con compilación automática de `main.wasm` y servidor HTTP en `http://localhost:8080`:

```powershell
air
```

Cada cambio en `main.go`, `index.html` o `cmd/devserver/main.go` recompilará `dist/main.wasm` y reiniciará el servidor automáticamente.
