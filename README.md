	# Bitext2TMX (Python Edition)

[![Català](https://img.shields.io/badge/Idioma-Català-blue)](#català)
[![English](https://img.shields.io/badge/Language-English-red)](#english)
[![Español](https://img.shields.io/badge/Idioma-Español-green)](#español)

---

<a name="català"></a>
## 1. Català

**Bitext2TMX (Python Edition)** és una eina moderna, lleugera i multiplataforma per alinear textos paral·lels i generar memòries de traducció en format **TMX 1.4**. Ha estat dissenyada com a alternativa directa a la versió clàssica en Java (`bitext2tmx`), eliminant els problemes de compatibilitat amb versions modernes de Windows, macOS i Linux.

### 📥 Descàrrega d'executables (Releases)
No cal tenir Python instal·lat per fer servir el programa. Pots descarregar les versions executables llestes per executar des de la secció de **[Releases]** d'aquest repositori:
* **Windows:** `Bitext2TMX.exe` (només cal fer doble clic; no obre cap consola negra).
* **macOS:** `Bitext2TMX.app`
* **Linux:** Binari `Bitext2TMX` (si cal, dona permisos d'execució amb `chmod +x Bitext2TMX`).

### ✨ Característiques principals
* **Suport natiu de documents:** Obre directament fitxers de text pla (`.txt`), Microsoft Word (`.docx`) i LibreOffice/OpenOffice (`.odt`) sense dependències externes.
* **Detecció automàtica d'idioma:** En obrir els documents d'origen i destí, l'aplicació detecta automàticament els idiomes (`langdetect`) i emplena els camps *Source lang* i *Target lang* (que sempre pots editar manualment).
* **Segmentació avançada amb SRX:** Utilitza un motor SRX 2.0 basat en l'algorisme de diferència de conjunts de `MTUOC-segmenter` (`candidate_break_points - non_break_points`) amb suport per a expressions regulars Unicode (`regex`).
  * **Per defecte:** Porta integrat el fitxer `segment.srx` amb regles per a desenes d'idiomes (català, anglès, castellà, francès, alemany, italià, polonès, etc.).
  * **Selecció d'SRX personalitzat:** Pots carregar el teu propi fitxer de regles en qualsevol moment des del botó **`Load SRX...`** o el menú **`File → Load SRX file...`**.
* **Autoalineació semàntica amb LaBSE:** El botó **`Auto-align (LaBSE)`** utilitza el model multilingüe `sentence-transformers/LaBSE` combinat amb programació dinàmica per resoldre automàticament desajustos d'alineació:
  * Emparellaments **1:1** (una frase amb una frase).
  * Fusions **2:1** i **1:2** (dues frases d'un idioma equivalents a una de l'altre).
  * Insercions/omissions **1:0** i **0:1** (notes extra o frases absents, deixant la cel·la oposada en blanc).
* **Interfície àgil i clara:** La barra superior està reservada a la gestió de fitxers i idiomes, mentre que totes les operacions d'edició i alineació estan agrupades a la part inferior, just sota els editors sincronitzats amb la taula.
* **Exportació TMX 1.4 estàndard:** Genera fitxers `.tmx` en codificació UTF-8 compatibles amb OmegaT, Trados Studio, MemoQ i altres eines TAO.

### 🚀 Com funciona (Pas a pas)
1. **Obre els documents:** Prem **`Open files`** i selecciona primer el fitxer d'**origen** i després el de **destí** (`.txt`, `.docx` o `.odt`).
2. **Verifica idiomes i segmentació:** Els codis d'idioma s'ompliran automàticament i el text es segmentarà segons les regles de `segment.srx`. Si vols fer servir un altre fitxer SRX, prem **`Load SRX...`** abans d'obrir els fitxers.
3. **Alinea automàticament (opcional):** Si els textos tenen frases fusionades o desfasades, prem **`Auto-align (LaBSE)`** i espera que el procés en segon pla reordeni les files. *(La primera vegada que s'executi en codi font descarregarà el model LaBSE (~1.8 GB) a la memòria cau.)*
4. **Revisa i ajusta manualment:** Fes clic a qualsevol fila per editar-la als panells inferiors (*Source Editor* / *Target Editor*) i fes servir els botons:
   * **Per columna:** `Join with next` (uneix amb la següent), `Split at cursor` (divideix pel cursor), `Insert blank` (insereix una cel·la buida i desplaça cap avall), `Delete & shift up` (esborra la cel·la i puja la resta) i `Apply text` (desa els canvis de text).
   * **Globals:** `Undo` (desfà l'última acció), `Delete row` (esborra la fila sencera), `Remove empty rows` (elimina files completament buides) i `Auto-align (LaBSE)`.
5. **Exporta la memòria:** Prem **`Save TMX`** per desar el resultat final en format `.tmx`.

### 🛠️ Execució des del codi font i compilació
```bash
# Dependències bàsiques
pip install langdetect regex

# Dependències opcionals per a l'autoalineació amb LaBSE
pip install sentence-transformers numpy

# Executar l'aplicació
python bitext2tmx.py

# Generar l'executable amb PyInstaller (Windows, macOS o Linux)
pip install pyinstaller
pyinstaller bitext2tmx.spec
```

---

<a name="english"></a>
## 2. English

**Bitext2TMX (Python Edition)** is a modern, lightweight, cross-platform tool for aligning parallel texts and generating **TMX 1.4** translation memories. It is designed as a drop-in replacement for the classic Java `bitext2tmx`, eliminating compatibility issues on modern Windows, macOS, and Linux systems.

### 📥 Executable Downloads (Releases)
You do not need Python installed to use this tool. Ready-to-run executable versions are available in the **[Releases]** section of this repository:
* **Windows:** `Bitext2TMX.exe` (double-click to run; no console window).
* **macOS:** `Bitext2TMX.app`
* **Linux:** `Bitext2TMX` binary (grant execute permissions with `chmod +x Bitext2TMX` if needed).

### ✨ Key Features
* **Native document support:** Opens plain text (`.txt`), Microsoft Word (`.docx`), and LibreOffice/OpenOffice (`.odt`) files directly with no external dependencies.
* **Automatic language detection:** Uses `langdetect` when opening source and target files to automatically fill the *Source lang* and *Target lang* fields (always editable by the user).
* **Advanced SRX segmentation:** Implements an SRX 2.0 segmenter based on `MTUOC-segmenter`'s set-difference algorithm (`candidate_break_points - non_break_points`) with Unicode regular expression support (`regex`).
  * **Built-in default:** Bundles `segment.srx` with rules for dozens of languages (English, Catalan, Spanish, French, German, Italian, Polish, etc.).
  * **Custom SRX selection:** Load any custom SRX rules file anytime via **`Load SRX...`** or **`File → Load SRX file...`**.
* **Semantic auto-alignment with LaBSE:** The **`Auto-align (LaBSE)`** button uses the multilingual `sentence-transformers/LaBSE` model combined with dynamic programming to automatically fix alignment mismatches:
  * **1:1** matches (sentence to sentence).
  * **2:1** and **1:2** merges (two sentences on one side matching one sentence on the other).
  * **1:0** and **0:1** skips (extra or missing sentences, leaving the opposite cell blank).
* **Clean, ergonomic layout:** The top toolbar holds file actions and language codes, while all editing and alignment operations sit neatly at the bottom below the table-aligned editors.
* **Standard TMX 1.4 export:** Outputs UTF-8 `.tmx` files compatible with OmegaT, Trados Studio, MemoQ, and other CAT tools.

### 🚀 How It Works (Step by Step)
1. **Open your documents:** Click **`Open files`** and select the **source** file first, followed by the **target** file (`.txt`, `.docx`, or `.odt`).
2. **Check languages & SRX rules:** Language codes are detected automatically and texts are segmented using `segment.srx`. To use a custom SRX file, click **`Load SRX...`** before opening your documents.
3. **Auto-align (optional):** If your files have merged or shifted sentences, click **`Auto-align (LaBSE)`** to realign them automatically in the background. *(The first run from source downloads the LaBSE model (~1.8 GB) to your local cache.)*
4. **Review & fine-tune manually:** Click any row to load it into the bottom editors (*Source Editor* / *Target Editor*) and use the controls:
   * **Per column:** `Join with next`, `Split at cursor`, `Insert blank`, `Delete & shift up`, and `Apply text`.
   * **Global:** `Undo`, `Delete row`, `Remove empty rows`, and `Auto-align (LaBSE)`.
5. **Export TMX:** Click **`Save TMX`** to save the aligned translation memory.

### 🛠️ Running from Source & Building
```bash
# Core dependencies
pip install langdetect regex

# Optional dependencies for LaBSE auto-alignment
pip install sentence-transformers numpy

# Run the application
python bitext2tmx.py

# Build the executable with PyInstaller (Windows, macOS, or Linux)
pip install pyinstaller
pyinstaller bitext2tmx.spec
```

---

<a name="español"></a>
## 3. Español

**Bitext2TMX (Python Edition)** es una herramienta moderna, ligera y multiplataforma para alinear textos paralelos y generar memorias de traducción en formato **TMX 1.4**. Ha sido diseñada como alternativa directa a la versión clásica en Java (`bitext2tmx`), eliminando los problemas de compatibilidad en versiones modernas de Windows, macOS y Linux.

### 📥 Descarga de ejecutables (Releases)
No necesitas tener Python instalado para utilizar el programa. Puedes descargar las versiones ejecutables listas para usar desde la sección de **[Releases]** de este repositorio:
* **Windows:** `Bitext2TMX.exe` (solo tienes que hacer doble clic; sin ventana de consola).
* **macOS:** `Bitext2TMX.app`
* **Linux:** Binario `Bitext2TMX` (si es necesario, dale permisos de ejecución con `chmod +x Bitext2TMX`).

### ✨ Características principales
* **Soporte nativo de documentos:** Abre directamente archivos de texto plano (`.txt`), Microsoft Word (`.docx`) y LibreOffice/OpenOffice (`.odt`) sin dependencias externas.
* **Detección automática de idioma:** Al abrir los documentos de origen y destino, la aplicación detecta automáticamente los idiomas (`langdetect`) y rellena los campos *Source lang* y *Target lang* (editables manualmente en cualquier momento).
* **Segmentación avanzada con SRX:** Utiliza un motor SRX 2.0 basado en el algoritmo de diferencia de conjuntos de `MTUOC-segmenter` (`candidate_break_points - non_break_points`) con soporte para expresiones regulares Unicode (`regex`).
  * **Por defecto:** Incluye el archivo `segment.srx` con reglas para decenas de idiomas (español, catalán, inglés, francés, alemán, italiano, polaco, etc.).
  * **Selección de SRX personalizado:** Puedes cargar tu propio archivo de reglas en cualquier momento mediante el botón **`Load SRX...`** o el menú **`File → Load SRX file...`**.
* **Autoalineación semántica con LaBSE:** El botón **`Auto-align (LaBSE)`** utiliza el modelo multilingüe `sentence-transformers/LaBSE` junto con programación dinámica para resolver automáticamente desajustes de alineación:
  * Emparejamientos **1:1** (una frase con una frase).
  * Fusiones **2:1** y **1:2** (dos frases de un idioma equivalentes a una del otro).
  * Inserciones/omisiones **1:0** y **0:1** (notas adicionales o frases ausentes, dejando la celda opuesta en blanco).
* **Interfaz ágil y ordenada:** La barra superior se reserva para la gestión de archivos e idiomas, mientras que todas las operaciones de edición y alineación están agrupadas en la parte inferior, justo debajo de los editores alineados con la tabla.
* **Exportación TMX 1.4 estándar:** Genera archivos `.tmx` en codificación UTF-8 compatibles con OmegaT, Trados Studio, MemoQ y otras herramientas TAO.

### 🚀 Cómo funciona (Paso a paso)
1. **Abre los documentos:** Pulsa **`Open files`** y selecciona primero el archivo de **origen** y después el de **destino** (`.txt`, `.docx` o `.odt`).
2. **Verifica idiomas y segmentación:** Los códigos de idioma se rellenarán automáticamente y el texto se segmentará según las reglas de `segment.srx`. Si deseas utilizar otro archivo SRX, pulsa **`Load SRX...`** antes de abrir los archivos.
3. **Alinea automáticamente (opcional):** Si los textos tienen frases fusionadas o desfasadas, pulsa **`Auto-align (LaBSE)`** para realinearlos automáticamente en segundo plano. *(La primera ejecución desde el código fuente descargará el modelo LaBSE (~1.8 GB) a la caché local.)*
4. **Revisa y ajusta manualmente:** Haz clic en cualquier fila para editarla en los paneles inferiores (*Source Editor* / *Target Editor*) y utiliza los botones:
   * **Por columna:** `Join with next` (unir con la siguiente), `Split at cursor` (dividir por el cursor), `Insert blank` (insertar celda vacía y desplazar hacia abajo), `Delete & shift up` (borrar celda y subir el resto) y `Apply text` (aplicar los cambios de texto).
   * **Globales:** `Undo` (deshacer última acción), `Delete row` (borrar la fila completa), `Remove empty rows` (eliminar filas completamente vacías) y `Auto-align (LaBSE)`.
5. **Exporta la memoria:** Pulsa **`Save TMX`** para guardar el resultado final en formato `.tmx`.

### 🛠️ Ejecución desde el código fuente y compilación
```bash
# Dependencias básicas
pip install langdetect regex

# Dependencias opcionales para la autoalineación con LaBSE
pip install sentence-transformers numpy

# Ejecutar la aplicación
python bitext2tmx.py

# Generar el ejecutable con PyInstaller (Windows, macOS o Linux)
pip install pyinstaller
pyinstaller bitext2tmx.spec
```
