# Detector de Repeticiones en Español para Word (`.docx`)

Aplicación web local, privada y fácil de usar para analizar manuscritos de Microsoft Word (`.docx`) en español, detectar repeticiones de palabras exactas, lemas (incluyendo verbos irregulares como *fui / iba / ir* o *hice / hecho / hacer*) y familias léxicas, revisarlas cómodamente sin saturación visual y descargar un nuevo `.docx` anotado conservando el formato original del libro.

---

## Cómo usarla (paso a paso)

1. **Abrir la aplicación:** Haz doble clic en **`INICIAR_APP.bat`** (en Windows) o ejecuta `npm.cmd run dev` desde la terminal y abre `http://localhost:5173` en tu navegador.
2. **Subir tu manuscrito:** Arrastra tu archivo `.docx` a la pantalla o pulsa **Elegir archivo .docx** (también puedes probar primero con **Probar con un texto de ejemplo**).
   - Todo el procesamiento ocurre **100 % en tu ordenador**; el documento no se sube a ningún servidor.
3. **Ajustar la búsqueda:**
   - **Ámbito:** *Por párrafo*, *Cada N oraciones* o *Ventana de N palabras*.
   - **Mínimo repeticiones:** Por defecto `2`.
   - **Detectar:**
     - *Palabras + lemas (verbos irregulares)*: agrupa conjugaciones, plurales, género y enclíticos (*mirándolo → mirar*).
     - *Lemas + familia léxica*: agrupa además palabras de la misma raíz (*caminar / caminante*).
     - *Solo palabras exactas*: coincidencia literal sin distinguir mayúsculas/minúsculas.
   - **Palabras vacías:** Pulsa *Palabras vacías* para añadir o quitar artículos, preposiciones o muletillas concretas que no quieras marcar.
4. **Revisar sin saturación visual:**
   - En **Modo Enfoque** (activo por defecto), haz clic en cualquier palabra marcada del texto o en un elemento del panel derecho para iluminar **únicamente sus parejas**, navegar entre ellas (*Anterior / Siguiente*) o ignorar falsos positivos antes de exportar.
   - Si prefieres ver todo coloreado a la vez, pulsa **Ver todos los colores**.
5. **Descargar el Word anotado:** Pulsa **Descargar Word** para obtener `<tu_archivo>_revisado.docx` con:
   - El formato original intacto (encabezados, negritas, cursivas, subrayado, alineación y comentarios previos).
   - Resaltado en colores pastel rotativos que evitan repetir color en grupos cercanos.
   - Comentarios nativos al margen indicando el lema/raíz y las formas emparejadas.

---

## Comandos para desarrollo y verificación

```powershell
# Instalar dependencias
npm.cmd install

# Iniciar en modo desarrollo
npm.cmd run dev

# Ejecutar pruebas automatizadas (NLP, ámbitos y validación OOXML de .docx)
npm.cmd test

# Comprobar tipos TypeScript y compilar versión de producción
npm.cmd run build

# Regenerar el diccionario español comprimido (public/data/lemmas-es.bin)
npm.cmd run build:dict
```

Consulta [NOTICE.md](NOTICE.md) para ver la atribución y licencia ODbL v1.0 del diccionario de lemas en español.
