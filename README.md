# Detector de Repeticiones en Español para Word (`.docx`)

Aplicación web local, privada y fácil de usar para analizar manuscritos de Microsoft Word (`.docx`) en español, detectar repeticiones de **palabras exactas, lemas y raíces léxicas en una sola pasada**, editar palabras directamente desde la interfaz con recálculo instantáneo y descargar un nuevo `.docx` con colores fieles por grupo y comentarios nativos conservando el formato original del libro.

---

## Cómo usarla (paso a paso)

1. **Abrir la aplicación:** Haz doble clic en **`INICIAR_APP.bat`** (en Windows) o ejecuta `npm.cmd run dev` desde la terminal y abre `http://localhost:5173` en tu navegador.
2. **Subir tu manuscrito:** Arrastra tu archivo `.docx` a la pantalla o pulsa **Elegir archivo .docx** (también puedes probar primero con **Probar con un texto de ejemplo**).
   - Todo el procesamiento ocurre **100 % en tu ordenador**; el documento no se sube a ningún servidor.
3. **Ajustar la búsqueda:**
   - **Ámbito:** *Por párrafo*, *Cada N oraciones* o *Ventana de N palabras*.
   - **Mínimo repeticiones:** Por defecto `2`.
   - **Detectar:**
     - **Completo (palabras + lemas + raíces)** *(por defecto)*: detecta en una única pasada coincidencias exactas, verbos irregulares (*fui / iba / ir*, *hice / hecho / hacer*), plurales, pronombres enclíticos (*mirándolo → mirar*) y familias léxicas (*caminar / caminante / camino*) sin duplicar marcas.
     - **Solo palabras exactas**: coincidencia literal sin distinguir mayúsculas/minúsculas.
   - **Palabras vacías:** Empieza vacía por defecto (`0` palabras excluidas) para que decidas qué excluir. Pulsa *Palabras vacías* para activar o desactivar categorías gramaticales completas (*Artículos*, *Preposiciones*, *Conjunciones*, *Pronombres*, *Determinantes*, *Adverbios*, *Verbos auxiliares*), ajustar palabras concretas o añadir términos en **«Personalizadas»**. Tus cambios se guardan automáticamente en el navegador y puedes vaciar toda la lista en cualquier momento.
4. **Revisar y corregir directamente:**
   - En **Modo Enfoque** (activo por defecto), haz clic en cualquier palabra repetida del texto o en el panel derecho para iluminar **únicamente sus parejas**, navegar entre ellas (*Anterior / Siguiente*), **reemplazar la palabra directamente** desde la caja de edición rápida o ignorar falsos positivos antes de exportar.
   - También puedes hacer clic sobre **cualquier otra palabra** del manuscrito para modificarla, y deshacer cambios en cualquier momento con **Deshacer** (`Ctrl+Z`).
   - Si prefieres ver todos los grupos coloreados a la vez, pulsa **Ver todos los colores**.
5. **Descargar el Word anotado:** Pulsa **Descargar Word** (y configura si lo deseas **Opciones Word**) para obtener `<tu_archivo>_revisado.docx` modificando el archivo original *in-place*:
   - Preservación estricta del 100 % del formato nativo (`styles.xml`, `numbering.xml`, `w:pPr`, `w:sectPr`, fuentes, tamaños, colores, negritas, cursivas, listas, tablas, encabezados, pies de página, notas al pie, imágenes y comentarios previos).
   - Colores claramente visibles y diferenciables por grupo mediante sombreado (`w:shd`) combinado con subrayado de color (`w:u`) en todas las apariciones.
   - **1 único comentario nativo por grupo** anclado únicamente a su primera aparición, con `w:author` mostrando el grupo (`«camin-» (×3)`, `«ir» (×2)`) y el listado exacto de todas sus ubicaciones (`Párrafo X, pal. Y`), dejando las demás apariciones libres del recuadro gris de comentario.
   - Casilla opcional **«Añadir superíndice de grupo en Word (¹, ², ³…)»** para insertar un superíndice numérico discreto al final de cada palabra marcada.

---

## Estructura del proyecto

```text
.
├── INICIAR_APP.bat              # Lanzador directo en Windows para usuarios no técnicos
├── NOTICE.md                    # Atribución y licencia ODbL v1.0 del diccionario español
├── README.md                    # Documentación de uso y arquitectura del proyecto
├── index.html                   # Documento HTML raíz de Vite
├── package.json                 # Dependencias y scripts npm (dev, build, test, build:dict)
├── tsconfig.json                # Configuración estricta de TypeScript
├── vite.config.ts               # Configuración de Vite y Vitest
├── public/
│   └── data/
│       └── lemmas-es.bin        # Diccionario morfológico español comprimido (uso 100 % offline)
├── scripts/
│   └── build-lemma-dict.mjs     # Script reproducible para generar public/data/lemmas-es.bin
└── src/
    ├── App.tsx                  # Estado principal, coordinación de análisis, edición y deshacer
    ├── main.tsx                 # Punto de entrada de React
    ├── index.css                # Estilos editoriales y diseño responsivo
    ├── types/
    │   └── index.ts             # Tipos TypeScript compartidos y paleta de colores sincronizada
    ├── nlp/                     # Motor lingüístico español y detección de repeticiones
    │   ├── lemmatizerEs.ts      # Cargador del diccionario, enclíticos y resolución de lemas/raíces
    │   ├── snowballEs.ts        # Implementación en TypeScript del stemmer Snowball español
    │   ├── stopwordsEs.ts       # Catálogo por categorías, palabras personalizadas y persistencia localStorage
    │   ├── repetitionEngine.ts  # Tokenizador, segmentador de oraciones y motor unificado de grupos
    │   └── __tests__/           # Pruebas unitarias (lematizador, stopwords y motor de repeticiones)
    ├── docx/                    # Lectura, edición en vivo y exportación OOXML sin pérdida de formato
    │   ├── xmlDom.ts            # Adaptador XML unificado (navegador y Node) y utilidades OOXML
    │   ├── docxParser.ts        # Lector de párrafos, estilos básicos y mapa exacto de caracteres
    │   ├── docxEditor.ts        # Edición directa de palabras en word/document.xml preservando formato
    │   ├── docxExporter.ts      # Aplicación de colores por grupo (w:shd / w:highlight) y comentarios
    │   └── __tests__/           # Pruebas de integración roundtrip de edición y exportación .docx
    ├── components/              # Componentes visuales de la interfaz web
    │   ├── ControlBar.tsx       # Barra superior de archivo, ámbito, modo, Deshacer y descarga
    │   ├── DocumentPreview.tsx  # Vista del manuscrito con Modo Enfoque y edición rápida en línea
    │   ├── RepetitionSidebar.tsx# Panel lateral de grupos activos e ignorados
    │   └── StopwordsModal.tsx   # Gestor por categorías, personalizadas, vaciado total y persistencia
    └── sample/
        └── sampleDocx.ts        # Generador en memoria del manuscrito .docx de ejemplo
```

---

## Comandos para desarrollo y verificación

```powershell
# Instalar dependencias
npm.cmd install

# Iniciar en modo desarrollo
npm.cmd run dev

# Ejecutar pruebas automatizadas (NLP, edición directa y validación OOXML de .docx)
npm.cmd test

# Comprobar tipos TypeScript y compilar versión de producción
npm.cmd run build

# Regenerar el diccionario español comprimido (public/data/lemmas-es.bin)
npm.cmd run build:dict
```

Consulta [NOTICE.md](NOTICE.md) para ver la atribución y licencia ODbL v1.0 del diccionario de lemas en español.
