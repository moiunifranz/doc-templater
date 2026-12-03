# EDTECH DOC-TEMPLATER (Versión Web Autónoma)

**DOC-TEMPLATER** es una herramienta de formateo automático para documentos de Microsoft Word (`.docx`) diseñada para aplicar estándares visuales e institucionales de manera rápida, uniforme y sin necesidad de instalar programas adicionales.

Esta versión web funciona **100 % en el navegador** (Google Chrome, Microsoft Edge y navegadores modernos) mediante WebAssembly (**Pyodide**, **Pillow**, **python-docx** y **JSZip**), por lo que puede alojarse directamente en **GitHub Pages** sin servidor backend ni base de datos.

---

## Funcionalidades principales

- **Soporte completo de orientación:** procesa documentos Word verticales, horizontales y mixtos con detección automática por sección o modo manual forzado.
- **Plantillas `.edd` (v1.0 y v1.1):** permite cargar y guardar plantillas completas con configuraciones de formato e imágenes institucionales independientes para orientación vertical y horizontal.
- **Gestión dinámica de recursos gráficos:** carga, reemplazo y eliminación de portada, encabezado, pie de página y contraportada (vertical y horizontal), con invalidación inmediata de caché.
- **Análisis real de dimensiones y recorte no destructivo:** detecta las dimensiones originales en píxeles, el área útil tras recortar márgenes blancos/transparentes y la altura física exacta en centímetros según el tamaño de papel (Carta, A4, Oficio).
- **Márgenes inteligentes y áreas seguras:** configuración independiente para páginas verticales y horizontales, protección automática contra superposición de encabezados/pies y vista previa sincronizada con el procesamiento real.
- **Formato integral del documento:** tipografía, títulos y subtítulos, portada con posicionamiento visual arrastrable, contraportada, numeración continua de páginas, índice automático (TOC) y formato avanzado de tablas (colores, bordes, filas alternas y alineación numérica).
- **Procesamiento masivo:** permite cargar varios archivos `.docx` en cola y descargar automáticamente un archivo `.docx` individual o un paquete `.zip` cuando se procesan múltiples documentos.
- **Consola Debug e Historial:** diagnóstico técnico del entorno web en tiempo real e historial detallado de actualizaciones.

---

## Cómo utilizar la versión web

1. Abre la dirección web publicada en **Google Chrome** o **Microsoft Edge**.
2. *(Opcional)* Carga una plantilla institucional `.edd` o sube tus propias imágenes de portada, encabezado, pie de página y contraportada desde la barra lateral izquierda.
3. Ajusta el tamaño de papel, la orientación y, si lo deseas, abre **Configurar Formato** para personalizar tipografías, portada, tablas, numeración y márgenes.
4. Arrastra uno o varios documentos `.docx` al área central (o haz clic en **Seleccionar Archivos**).
5. Haz clic en **INICIAR PROCESO**.
   - La primera vez que presiones el botón en una sesión, el navegador inicializará el motor local WebAssembly (puede tardar unos segundos).
   - Al terminar, el navegador descargará automáticamente el documento formateado (`.docx`) o un archivo `.zip` si procesaste varios documentos.

---

## Cómo cargar y guardar plantillas `.edd`

- **Cargar plantilla:** en el panel izquierdo, dentro de **Plantillas**, haz clic en **Cargar** y selecciona un archivo `.edd` (compatible con versiones `1.0` y `1.1`). Se restaurarán automáticamente los estilos y las imágenes asociadas.
- **Guardar plantilla:** una vez configurados tus estilos e imágenes (verticales y/o horizontales), haz clic en **Guardar**, escribe el nombre deseado y se descargará tu archivo `.edd` versión `1.1` listo para compartir con tu equipo.

> **Nota:** Por motivos de privacidad, la versión publicada en GitHub Pages no incluye plantillas ni imágenes institucionales precargadas; cada usuario carga su propia plantilla `.edd` localmente en su navegador.

---

## Privacidad y seguridad

- **Procesamiento 100 % local en el navegador:** los documentos Word (`.docx`), las imágenes y las plantillas `.edd` que cargues se procesan únicamente en la memoria de tu propia computadora mediante WebAssembly.
- **Sin subida a servidores:** ningún archivo del usuario se envía a servidores externos, bases de datos ni servicios de terceros.
- **Dependencias públicas de ejecución:** la página descarga desde CDN públicos únicamente el código estándar de las bibliotecas **JSZip** (`cdnjs.cloudflare.com`) y **Pyodide** (`cdn.jsdelivr.net`), junto con el paquete `python-docx` para ejecutar Python dentro del navegador. Ningún dato del usuario se transmite a esos servicios.

---

## Limitaciones conocidas de la versión web

- **Exportación a PDF:** disponible únicamente en la versión de escritorio/local. En navegador se exporta en formato `.docx`.
- **OCR de tablas desde imágenes:** la extracción OCR de tablas requiere Tesseract nativo (`img2table`) y no está disponible en la versión web (solo en la versión local).
- **Primera carga del motor:** al procesar el primer documento de la sesión, el navegador necesita conexión a internet para descargar el motor Pyodide y sus paquetes de Python.
- **Documentos o lotes muy grandes:** al ejecutarse en la memoria del navegador, se recomienda procesar archivos muy pesados en lotes moderados.

---

## Créditos y autoría

- **Desarrollo original:** Israel Llanque.
- **Actualizaciones, mejoras y mantenimiento:** Moises Luna.
- **Repositorio original:** <https://github.com/israx90/DOC-TEMPLATER>

### Aviso sobre licencia

En los archivos locales del proyecto no se encontró un archivo `LICENSE` explícito del repositorio original. Antes de realizar una redistribución pública abierta, verifica los términos de licencia o cuenta con la autorización correspondiente del autor original (Israel Llanque), manteniendo siempre las atribuciones de autoría.
