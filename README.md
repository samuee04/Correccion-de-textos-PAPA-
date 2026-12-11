# Detector de Repeticiones en Español para Word (`.docx`)

Aplicación web sencilla y privada para analizar documentos de Microsoft Word (`.docx`) en español, detectar repeticiones de **palabras exactas, lemas y raíces léxicas en una sola pasada**, corregir palabras directamente desde la pantalla y descargar un nuevo `.docx` con colores claros por grupo, comentario único por grupo con posiciones y el formato original intacto al 100 %.

> **Privacidad total:** Todo el análisis y la modificación del documento se ejecutan directamente en el navegador del usuario. Ningún manuscrito se sube ni se envía a ningún servidor.

---

## Cómo usar la aplicación (para el usuario final)

### Opción recomendada: abrir el enlace web (sin instalar nada)
Una vez publicado en GitHub Pages, basta con abrir la URL en cualquier navegador moderno (Chrome, Edge, Firefox o Safari):

- **Enlace de la aplicación:** `https://samuee04.github.io/Correccion-de-textos-PAPA-/`

Pasos de uso:
1. Arrastra tu documento Word (`.docx`) a la pantalla o pulsa **Elegir archivo .docx** (también puedes probar primero con **Probar con un texto de ejemplo**).
2. Ajusta si lo deseas el **Ámbito** (*Por párrafo*, *Cada N oraciones* o *Ventana de N palabras*) y el **Mínimo de repeticiones**.
3. En **Palabras vacías** (vacía por defecto), activa las categorías gramaticales que quieras omitir (*Artículos*, *Preposiciones*, etc.) o añade palabras en **Personalizadas**; tu elección queda guardada automáticamente en tu navegador.
4. En **Modo Enfoque**, haz clic sobre cualquier palabra marcada (o sobre cualquier palabra normal) para iluminar sus parejas, **sustituirla o eliminarla** al instante (limpiando automáticamente espacios dobles y espacios junto a signos de puntuación) o ignorar falsos positivos antes de exportar.
5. Activa **Editar texto** (o haz **doble clic** sobre cualquier palabra) para escribir directamente sobre el manuscrito, separar párrafos con `Enter` o unirlos con `Retroceso`, manteniendo sincronizados los resaltados y el formato original del `.docx`.
6. Pulsa **Descargar Word** (y configura si quieres **Opciones Word**, incluida la casilla **«Añadir superíndice de grupo en Word (¹, ², ³…)»**) para obtener `<tu_archivo>_revisado.docx`, donde cada comentario de grupo se ancla en su **última aparición** para que permanezca intacto si borras la primera aparición al revisar de arriba abajo.

---

## Publicación gratuita en GitHub Pages (Opción A)

El repositorio incluye el flujo automático [`.github/workflows/deploy.yml`](.github/workflows/deploy.yml) que ejecuta las pruebas, compila la aplicación y la publica en cada `git push` a `main`:

1. Entra en tu repositorio en GitHub → **Settings** → **Pages**.
2. En **Build and deployment → Source**, elige **GitHub Actions**.
3. Tras el siguiente `push` (o ejecutando el workflow manualmente desde la pestaña **Actions**), la app quedará disponible en `https://samuee04.github.io/Correccion-de-textos-PAPA-/`.

> **¿El repositorio tiene que ser público?**
> - En el plan gratuito de GitHub (**GitHub Free**), **GitHub Pages requiere que el repositorio sea público**. Esto es totalmente seguro para tus libros porque el repositorio solo contiene el código de la herramienta: ningún archivo `.docx` ni texto del usuario se guarda ni se envía a GitHub.
> - Si prefieres mantener el repositorio **privado**, puedes conectar exactamente este mismo repositorio de forma gratuita en **Vercel** o **Cloudflare Pages** (comando de compilación `npm run build` y carpeta de salida `dist`); la app ya usa rutas relativas (`base: './'`) y funcionará sin cambiar nada de código.

---

## Estructura del proyecto

```text
.
├── .github/
│   └── workflows/
│       └── deploy.yml                # Flujo CI/CD: tests, build y publicación automática en GitHub Pages
├── public/
│   └── data/
│       └── lemmas-es.bin             # Diccionario morfológico español comprimido (uso 100 % offline)
├── scripts/
│   ├── build-lemma-dict.mjs          # Script reproducible para generar public/data/lemmas-es.bin
│   └── iniciar-local.bat             # Lanzador de doble clic en Windows para arranque local
├── src/
│   ├── main.tsx                      # Punto de entrada de React
│   ├── App.tsx                       # Estado global, coordinación de análisis, edición y deshacer
│   ├── vite-env.d.ts                 # Declaraciones de tipos de Vite
│   ├── styles/
│   │   └── app.css                   # Estilos editoriales y diseño responsivo
│   ├── types/
│   │   └── index.ts                  # Tipos TypeScript compartidos y paleta de colores sincronizada
│   ├── core/                         # Lógica de dominio desacoplada de la interfaz
│   │   ├── nlp/                      # Motor lingüístico español y detección de repeticiones
│   │   │   ├── lemmatizerEs.ts       # Carga del diccionario, enclíticos y resolución de lemas/raíces
│   │   │   ├── snowballEs.ts         # Implementación en TypeScript del stemmer Snowball español
│   │   │   ├── stopwordsEs.ts        # Catálogo por categorías, personalizadas y persistencia localStorage
│   │   │   └── repetitionEngine.ts   # Tokenizador, segmentador de oraciones y agrupación unificada
│   │   ├── docx/                     # Lectura, edición in-place y exportación OOXML (.docx)
│   │   │   ├── xmlDom.ts             # Adaptador XML unificado (navegador y Node) y utilidades OOXML
│   │   │   ├── textDiff.ts           # Diff mínimo por tokens y proyección de estilos en edición directa
│   │   │   ├── docxParser.ts         # Lector de párrafos, estilos básicos y mapa exacto de caracteres
│   │   │   ├── docxEditor.ts         # Edición/eliminación inteligente, diff por párrafo y split/merge en XML
│   │   │   └── docxExporter.ts       # Exportación: w:shd + w:u, 1 comentario en la última aparición y superíndices
│   │   └── samples/
│   │       └── sampleDocx.ts         # Generador en memoria del manuscrito .docx de ejemplo
│   └── components/                   # Componentes de interfaz en español (React)
│       ├── ControlBar.tsx            # Barra de archivo, ámbito, modo, Editar texto, Deshacer, Opciones Word y descarga
│       ├── DocumentPreview.tsx       # Vista del manuscrito, Modo Enfoque, barra rápida (sustituir/eliminar) y edición
│       ├── EditableParagraph.tsx     # Párrafo editable in-place con preservación de cursor, tildes y split/merge
│       ├── RepetitionSidebar.tsx     # Panel lateral de grupos activos, etiquetas e ignorados
│       └── StopwordsModal.tsx        # Gestor de palabras vacías por categorías y personalizadas
├── tests/                            # Pruebas automatizadas centralizadas (Vitest)
│   ├── docx/
│   │   ├── docxEditor.test.ts        # Pruebas de eliminación inteligente, diff por párrafo y división/unión de párrafos
│   │   └── docxRoundtrip.test.ts     # Pruebas roundtrip OOXML (formato, comentarios en última aparición y superíndices)
│   └── nlp/
│       ├── lemmatizerEs.test.ts      # Pruebas de verbos irregulares, enclíticos y raíces
│       ├── repetitionEngine.test.ts  # Pruebas de ámbitos, modo unificado y filtrado de stopwords
│       └── stopwordsEs.test.ts       # Pruebas de categorías, inicio vacío y persistencia localStorage
├── index.html                        # HTML raíz de Vite
├── package.json                      # Dependencias y scripts npm
├── tsconfig.json                     # Configuración estricta de TypeScript
├── vite.config.ts                    # Configuración de Vite (base: './') y Vitest
└── NOTICE.md                         # Atribución y licencia ODbL v1.0 del diccionario español
```

---

## Desarrollo y ejecución local

Si quieres probar o modificar la aplicación en tu equipo:

```powershell
# 1. Instalar dependencias
npm.cmd install

# 2. Arrancar servidor de desarrollo local (http://localhost:5173)
npm.cmd run dev
# (También puedes hacer doble clic en scripts\iniciar-local.bat en Windows)

# 3. Ejecutar todas las pruebas automatizadas (NLP, stopwords y exportación .docx)
npm.cmd test

# 4. Comprobar tipos TypeScript y compilar para producción en dist/
npm.cmd run build

# 5. Previsualizar localmente la versión compilada de producción
npm.cmd run preview

# 6. Regenerar el diccionario español comprimido (public/data/lemmas-es.bin)
npm.cmd run build:dict
```

Consulta [NOTICE.md](NOTICE.md) para ver la atribución y licencia ODbL v1.0 del diccionario de lemas en español.
