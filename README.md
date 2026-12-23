# Bitext2TMX & MultiText2TMX (Python Edition)

[![Català](https://img.shields.io/badge/Idioma-Català-blue)](#1-català)
[![English](https://img.shields.io/badge/Language-English-red)](#2-english)
[![Español](https://img.shields.io/badge/Idioma-Español-green)](#3-español)

---

## 1. Català

Aquest repositori conté dues eines modernes, lleugeres i multiplataforma per alinear textos paral·lels i generar memòries de traducció en format **TMX 1.4** i fulls de càlcul (**CSV, Excel i LibreOffice/OpenOffice Calc**), tant a nivell de **segment** com de **paràgraf**:

- **`Bitext2TMX`**: Eina clàssica per alinear **dos documents** (origen i destí), dissenyada com a alternativa directa a la versió en Java (`bitext2tmx`).
- **`MultiText2TMX`**: Versió multilingüe per alinear **qualsevol nombre de documents alhora** (3, 4, 5 o més idiomes) a partir d'un idioma *pivot*, amb revisió per parelles i exportació/importació multiformat.

### 📥 Descàrrega d'executables (Releases)
No cal tenir Python instal·lat per fer servir els programes. Pots descarregar les versions executables llestes per executar des de la secció de **[Releases]** d'aquest repositori (distribucions en mode carpeta amb `_internal` per a un arrencament instantani):
- **Windows:** `Bitext2TMX.exe` / `MultiText2TMX.exe` (mantingues la carpeta `_internal` al seu costat).
- **macOS:** `Bitext2TMX.app` / `MultiText2TMX.app`.
  - *Nota per a macOS:* com que les aplicacions no estan signades amb un certificat de desenvolupador d'Apple, executa el fitxer **`unlock.command`** inclòs al costat de cada `.app` (doble clic) abans d'obrir-les per primera vegada per eliminar la quarantena de Gatekeeper.
- **Linux:** Binaris `Bitext2TMX` / `MultiText2TMX` (si cal, dona permisos d'execució amb `chmod +x`).

#### Model de detecció de llengua FastText (`lid.176.bin`)
Per utilitzar la detecció de llengua amb **FastText** (recomanada per la seva velocitat i perquè permet reentrenar el model fàcilment per a dominis o llengües minoritàries), cal el fitxer **`lid.176.bin`**. El pots descarregar des de:
- La secció de **[Releases]** d'aquest repositori, o bé
- Directament des de Meta / FastText: <https://dl.fbaipublicfiles.com/fasttext/supervised-models/lid.176.bin>

Col·loca el fitxer `lid.176.bin` al costat de l'executable/script, o selecciona'n la ruta manualment des de la pestanya **`Config`**.

### ✨ Característiques principals
- **Suport natiu de documents:** Obre directament fitxers de text pla (`.txt`), Microsoft Word (`.docx`) i LibreOffice/OpenOffice (`.odt`) sense dependències externes.
- **Pestanya de configuració (`Config`):**
  - **Motor de detecció de llengua:** Tria entre **`langdetect`** i **`fasttext` (`lid.176.bin`)** amb selector de ruta del model. Inclou compatibilitat automàtica amb **NumPy 2.x** per evitar errors interns de la llibreria `fasttext`.
  - **Segmentació SRX:** Gestiona el fitxer de regles SRX 2.0 (per defecte porta integrat `segment.srx`). Pots seleccionar-ne un de personalitzat en qualsevol moment.
- **Llengua automàtica editable manualment:**
  - En obrir els fitxers, la llengua es detecta automàticament amb el motor configurat.
  - A **`Bitext2TMX`**, pots modificar lliurement els codis de llengua a les caixes `Source lang` i `Target lang`.
  - A **`MultiText2TMX`**, pots canviar la llengua de qualsevol document amb el botó **`Change lang...`** o fent **doble clic** sobre el document a la llista.
- **Segmentació avançada amb SRX:** Utilitza un motor SRX 2.0 basat en l'algorisme de diferència de conjunts de `MTUOC-segmenter` (`candidate_break_points - non_break_points`) amb suport per a expressions regulars Unicode (`regex`).
- **Autoalineació semàntica amb LaBSE (en dues passades):**
  - **Primera passada:** Programació dinàmica per a emparellaments **1:1**, fusions **2:1** / **1:2** i insercions/omissions **1:0** / **0:1**.
  - **Segona passada (només si queden buits):** *Look-ahead* intel·ligent que resol fusions complexes **1:3, 1:4, 3:1 i 4:1** només allà on han quedat cel·les sense alinear.
- **Alineació multilingüe (`MultiText2TMX`):** Afegeix tots els documents que vulguis, tria un idioma **Pivot**, alinea'ls tots alhora (propagant automàticament les fusions i els IDs de paràgraf) i revisa'ls de dos en dos amb **`Left view`** i **`Right view`**.
- **Control de qualitat amb `Rescore`:**
  - Verifica la **llengua detectada** de **cada segment i cada paràgraf** amb el detector seleccionat a `Config`.
  - Calcula la **similitud cosinus LaBSE** entre origen i destí (a `Bitext2TMX`) o de cada llengua respecte al **pivot** seleccionat (a `MultiText2TMX`).
  - Mostra els resultats en temps real a la taula principal (`SLang`, `TLang`, `Sim` / `LLang`, `RLang`, `RSim`).
  - A `MultiText2TMX`, pots canviar el **`Pivot`** després de fer un `Rescore` i tornar-lo a executar per recalcular totes les similituds respecte al nou pivot.
- **Exportació en dos nivells (segments i paràgrafs) i reobertura de projectes:**
  - **CSV (UTF-8):** En exportar com a `nom.csv`, genera automàticament dos fitxers: **`nom-seg.csv`** (alineació per segments) i **`nom-para.csv`** (alineació reconstruïda per paràgrafs).
  - **Excel (`.xlsx` amb `openpyxl`) i LibreOffice/OpenOffice Calc (`.ods` amb `odfpy`):** Genera un únic fitxer amb dues pestanyes: **`Segments`** i **`Paragraphs`**.
  - Si s'ha executat **`Rescore`**, totes dues sortides inclouen automàticament les columnes de llengua detectada i similitud cosinus.
  - **Obrir projectes guardats:** Tant `Bitext2TMX` com `MultiText2TMX` permeten tornar a obrir fitxers **`.csv`**, **`.xlsx`** i **`.ods`** amb **`Open CSV/XLSX/ODS`** per continuar treballant en una alineació.
  - **TMX 1.4** (UTF-8) compatible amb OmegaT, Trados Studio, MemoQ i altres eines TAO.
- **Botó `Close / New`:** Neteja el projecte actual per començar-ne un de nou des de zero mantenint els models de **LaBSE** i **FastText** carregats a la memòria.

### 🚀 Com funciona `Bitext2TMX` (2 documents)
1. *(Opcional)* Ves a la pestanya **`Config`** per triar el detector de llengua (`langdetect` o `fasttext` + ruta a `lid.176.bin`) i el fitxer SRX (`segment.srx` per defecte).
2. Prem **`Open files`** i selecciona el fitxer d'**origen** i el de **destí** (`.txt`, `.docx` o `.odt`), o **`Open CSV/XLSX/ODS`** per reprendre un projecte guardat.
3. Verifica (i si cal modifica manualment) els idiomes detectats a `Source lang` i `Target lang`.
4. Prem **`Auto-align (LaBSE)`** per reordenar i fusionar automàticament les files.
5. Revisa i ajusta manualment amb `Join with next`, `Split at cursor`, `Insert blank`, `Delete & shift up`, `Apply text`, `Undo`, `Delete row` o `Remove empty rows`.
6. *(Opcional)* Prem **`Rescore`** per verificar la llengua i la similitud cosinus de cada segment i paràgraf.
7. Desa el resultat amb **`Save TMX`** o **`Export CSV/XLSX/ODS`** (genera els nivells de segments i paràgrafs).
8. Prem **`Close / New`** quan vulguis començar un nou projecte des de zero.

### 🌐 Com funciona `MultiText2TMX` (N documents)
1. *(Opcional)* Ves a la pestanya **`Config`** per triar el detector de llengua (`langdetect` o `fasttext` + ruta a `lid.176.bin`) i el fitxer SRX.
2. Prem **`Add document(s)...`** per afegir dos o més documents a la llista (o **`Open CSV/XLSX/ODS`** per reprendre un projecte multilingüe).
3. Si cal canviar la llengua detectada d'algun document, selecciona'l i prem **`Change lang...`** (o fes-hi doble clic).
4. Tria quin document farà d'ancoratge al desplegable **`Pivot (alignment anchor)`**.
5. Prem **`Auto-align ALL (LaBSE)`** per alinear tots els idiomes contra el *pivot* mantenint sincronitzats tant els segments com els paràgrafs.
6. Fes servir **`Left view`** i **`Right view`** per escollir quina parella d'idiomes vols revisar o editar en cada moment.
7. *(Opcional)* Prem **`Rescore`** per verificar la llengua i la similitud cosinus de cada segment i paràgraf respecte al *pivot* seleccionat.
8. Desa el resultat amb **`Save TMX`** (TMX 1.4 multilingüe) o **`Export CSV/XLSX/ODS`**.

### 🛠️ Requisits, execució des del codi font i compilació
- **Python 3.10 o superior** (recomanat 3.11) amb `tkinter` inclòs.

```bash
# Dependències bàsiques (detecció amb langdetect i segmentació SRX)
pip install langdetect regex

# Dependència opcional per a detecció de llengua amb FastText (compatible amb NumPy 2.x)
pip install fasttext-wheel

# Dependències per a l'autoalineació i el Rescore amb LaBSE
pip install sentence-transformers numpy

# Dependències per exportar i importar Excel (.xlsx) i LibreOffice/OpenOffice Calc (.ods)
pip install openpyxl odfpy

# Executar les aplicacions
python bitext2tmx.py
python multitext2tmx.py

# Generar els executables amb PyInstaller (mode onedir amb carpeta _internal)
pip install pyinstaller
python -m PyInstaller --clean bitext2tmx.spec
python -m PyInstaller --clean multitext2tmx.spec
```

---

## 2. English

This repository contains two modern, lightweight, cross-platform tools for aligning parallel texts and generating translation memories in **TMX 1.4** format and spreadsheets (**CSV, Excel, and LibreOffice/OpenOffice Calc**), at both the **segment** and **paragraph** levels:

- **`Bitext2TMX`**: Classic tool to align **two documents** (source and target), designed as a direct alternative to the Java version (`bitext2tmx`).
- **`MultiText2TMX`**: Multilingual version to align **any number of documents at once** (3, 4, 5, or more languages) using a *pivot* language, with side-by-side pair review and multi-format export/import.

### 📥 Executable Downloads (Releases)
Python is not required to run the apps. You can download ready-to-run executables from the **[Releases]** section of this repository (folder-mode distributions with `_internal` for instant startup):
- **Windows:** `Bitext2TMX.exe` / `MultiText2TMX.exe` (keep the `_internal` folder next to the executable).
- **macOS:** `Bitext2TMX.app` / `MultiText2TMX.app`.
  - *macOS note:* because the apps are not signed with an Apple Developer certificate, run the included **`unlock.command`** file next to each `.app` (double-click) before opening them for the first time to remove the Gatekeeper quarantine flag.
- **Linux:** `Bitext2TMX` / `MultiText2TMX` binaries (if needed, grant execution permissions with `chmod +x`).

#### FastText Language Detection Model (`lid.176.bin`)
To use **FastText** language detection (recommended for its speed and because the model can be easily retrained for custom domains or low-resource languages), you need the **`lid.176.bin`** file. You can download it from:
- The **[Releases]** section of this repository, or
- Directly from Meta / FastText: <https://dl.fbaipublicfiles.com/fasttext/supervised-models/lid.176.bin>

Place `lid.176.bin` next to the executable/script, or select its path manually from the **`Config`** tab.

### ✨ Key Features
- **Native Document Support:** Directly opens plain text (`.txt`), Microsoft Word (`.docx`), and LibreOffice/OpenOffice (`.odt`) files without external dependencies.
- **Configuration Tab (`Config`):**
  - **Language Detection Engine:** Choose between **`langdetect`** and **`fasttext` (`lid.176.bin`)** with a model path selector. Includes automatic **NumPy 2.x** compatibility to avoid internal `fasttext` errors.
  - **SRX Segmentation:** Manage the SRX 2.0 rules file (`segment.srx` is bundled by default). You can select a custom file at any time.
- **Automatic Language Detection (Manually Editable):**
  - Languages are detected automatically when opening files using the configured engine.
  - In **`Bitext2TMX`**, you can freely edit the language codes in the `Source lang` and `Target lang` fields.
  - In **`MultiText2TMX`**, you can change the language of any document using the **`Change lang...`** button or by **double-clicking** the document in the list.
- **Advanced SRX Segmentation:** Uses an SRX 2.0 engine based on `MTUOC-segmenter`'s set-difference algorithm (`candidate_break_points - non_break_points`) with Unicode regular expression support (`regex`).
- **Two-Pass Semantic Auto-alignment with LaBSE:**
  - **First pass:** Dynamic programming for **1:1** matches, **2:1** / **1:2** merges, and **1:0** / **0:1** insertions/omissions.
  - **Second pass (only if gaps remain):** Smart *look-ahead* that resolves complex **1:3, 1:4, 3:1, and 4:1** merges only where unaligned cells remain.
- **Multilingual Alignment (`MultiText2TMX`):** Add as many documents as you want, pick a **Pivot** language, align them all at once (automatically propagating merges and paragraph IDs), and review them in pairs using **`Left view`** and **`Right view`**.
- **Quality Control with `Rescore`:**
  - Verifies the **detected language** of **every segment and paragraph** using the detector selected in `Config`.
  - Computes the **LaBSE cosine similarity** between source and target (in `Bitext2TMX`) or between each language and the selected **pivot** (in `MultiText2TMX`).
  - Displays results live in the main table (`SLang`, `TLang`, `Sim` / `LLang`, `RLang`, `RSim`).
  - In `MultiText2TMX`, you can change the **`Pivot`** after running `Rescore` and run it again to recompute all similarities against the new pivot.
- **Two-Level Export (Segments & Paragraphs) and Project Reopening:**
  - **CSV (UTF-8):** Exporting as `name.csv` automatically creates two files: **`name-seg.csv`** (segment-level alignment) and **`name-para.csv`** (reconstructed paragraph-level alignment).
  - **Excel (`.xlsx` via `openpyxl`) and LibreOffice/OpenOffice Calc (`.ods` via `odfpy`):** Creates a single file with two sheets: **`Segments`** and **`Paragraphs`**.
  - If **`Rescore`** has been run, both outputs automatically include the detected language and cosine similarity columns.
  - **Reopen saved projects:** Both `Bitext2TMX` and `MultiText2TMX` can reopen **`.csv`**, **`.xlsx`**, and **`.ods`** files via **`Open CSV/XLSX/ODS`** to continue working on an alignment.
  - **TMX 1.4** (UTF-8) compatible with OmegaT, Trados Studio, MemoQ, and other CAT tools.
- **`Close / New` Button:** Clears the current project to start fresh from scratch while keeping the **LaBSE** and **FastText** models loaded in memory.

### 🚀 How `Bitext2TMX` Works (2 documents)
1. *(Optional)* Go to the **`Config`** tab to choose the language detector (`langdetect` or `fasttext` + path to `lid.176.bin`) and the SRX file (`segment.srx` by default).
2. Click **`Open files`** and select the **source** and **target** files (`.txt`, `.docx`, or `.odt`), or **`Open CSV/XLSX/ODS`** to resume a saved project.
3. Verify (and manually edit if needed) the detected languages in `Source lang` and `Target lang`.
4. Click **`Auto-align (LaBSE)`** to automatically reorder and merge rows.
5. Review and fine-tune manually using `Join with next`, `Split at cursor`, `Insert blank`, `Delete & shift up`, `Apply text`, `Undo`, `Delete row`, or `Remove empty rows`.
6. *(Optional)* Click **`Rescore`** to check the language and cosine similarity of every segment and paragraph.
7. Save the result with **`Save TMX`** or **`Export CSV/XLSX/ODS`** (exports both segment and paragraph levels).
8. Click **`Close / New`** whenever you want to start a new project from scratch.

### 🌐 How `MultiText2TMX` Works (N documents)
1. *(Optional)* Go to the **`Config`** tab to choose the language detector (`langdetect` or `fasttext` + path to `lid.176.bin`) and the SRX file.
2. Click **`Add document(s)...`** to add two or more documents to the list (or **`Open CSV/XLSX/ODS`** to resume a multilingual project).
3. If you need to change a document's detected language, select it and click **`Change lang...`** (or double-click it).
4. Choose which document will act as the anchor in the **`Pivot (alignment anchor)`** dropdown.
5. Click **`Auto-align ALL (LaBSE)`** to align all languages against the *pivot* while keeping both segments and paragraphs synchronized.
6. Use **`Left view`** and **`Right view`** to select which language pair you want to review or edit at any moment.
7. *(Optional)* Click **`Rescore`** to verify the language and cosine similarity of every segment and paragraph against the selected *pivot*.
8. Save the result with **`Save TMX`** (multilingual TMX 1.4) or **`Export CSV/XLSX/ODS`**.

### 🛠️ Requirements, Running from Source & Building
- **Python 3.10 or higher** (3.11 recommended) with `tkinter` included.

```bash
# Core dependencies (langdetect and SRX segmentation)
pip install langdetect regex

# Optional dependency for FastText language detection (NumPy 2.x compatible)
pip install fasttext-wheel

# Dependencies for LaBSE auto-alignment and Rescore
pip install sentence-transformers numpy

# Dependencies for Excel (.xlsx) and LibreOffice/OpenOffice Calc (.ods) export/import
pip install openpyxl odfpy

# Run the applications
python bitext2tmx.py
python multitext2tmx.py

# Build executables with PyInstaller (onedir mode with _internal folder)
pip install pyinstaller
python -m PyInstaller --clean bitext2tmx.spec
python -m PyInstaller --clean multitext2tmx.spec
```

---

## 3. Español

Este repositorio contiene dos herramientas modernas, ligeras y multiplataforma para alinear textos paralelos y generar memorias de traducción en formato **TMX 1.4** y hojas de cálculo (**CSV, Excel y LibreOffice/OpenOffice Calc**), tanto a nivel de **segmento** como de **párrafo**:

- **`Bitext2TMX`**: Herramienta clásica para alinear **dos documentos** (origen y destino), diseñada como alternativa directa a la versión en Java (`bitext2tmx`).
- **`MultiText2TMX`**: Versión multilingüe para alinear **cualquier número de documentos a la vez** (3, 4, 5 o más idiomas) a partir de un idioma *pivot*, con revisión por pares y exportación/importación multiformato.

### 📥 Descarga de ejecutables (Releases)
No es necesario tener Python instalado para usar los programas. Puedes descargar las versiones ejecutables listas para usar desde la sección de **[Releases]** de este repositorio (distribuciones en modo carpeta con `_internal` para un arranque instantáneo):
- **Windows:** `Bitext2TMX.exe` / `MultiText2TMX.exe` (mantén la carpeta `_internal` al lado).
- **macOS:** `Bitext2TMX.app` / `MultiText2TMX.app`.
  - *Nota para macOS:* como las aplicaciones no están firmadas con un certificado de desarrollador de Apple, ejecuta el archivo **`unlock.command`** incluido junto a cada `.app` (doble clic) antes de abrirlas por primera vez para eliminar la cuarentena de Gatekeeper.
- **Linux:** Binarios `Bitext2TMX` / `MultiText2TMX` (si es necesario, otorga permisos de ejecución con `chmod +x`).

#### Modelo de detección de idioma FastText (`lid.176.bin`)
Para utilizar la detección de idioma con **FastText** (recomendada por su velocidad y porque permite reentrenar el modelo fácilmente para dominios específicos o lenguas minoritarias), se necesita el archivo **`lid.176.bin`**. Puedes descargarlo desde:
- La sección de **[Releases]** de este repositorio, o bien
- Directamente desde Meta / FastText: <https://dl.fbaipublicfiles.com/fasttext/supervised-models/lid.176.bin>

Coloca el archivo `lid.176.bin` junto al ejecutable/script, o selecciona su ruta manualmente desde la pestaña **`Config`**.

### ✨ Características principales
- **Soporte nativo de documentos:** Abre directamente archivos de texto plano (`.txt`), Microsoft Word (`.docx`) y LibreOffice/OpenOffice (`.odt`) sin dependencias externas.
- **Pestaña de configuración (`Config`):**
  - **Motor de detección de idioma:** Elige entre **`langdetect`** y **`fasttext` (`lid.176.bin`)** con selector de ruta del modelo. Incluye compatibilidad automática con **NumPy 2.x** para evitar errores internos de la librería `fasttext`.
  - **Segmentación SRX:** Gestiona el archivo de reglas SRX 2.0 (`segment.srx` integrado por defecto). Puedes seleccionar un archivo personalizado en cualquier momento.
- **Idioma automático editable manualmente:**
  - Al abrir los archivos, el idioma se detecta automáticamente con el motor configurado.
  - En **`Bitext2TMX`**, puedes modificar libremente los códigos de idioma en las cajas `Source lang` y `Target lang`.
  - En **`MultiText2TMX`**, puedes cambiar el idioma de cualquier documento con el botón **`Change lang...`** o haciendo **doble clic** sobre el documento en la lista.
- **Segmentación avanzada con SRX:** Utiliza un motor SRX 2.0 basado en el algoritmo de diferencia de conjuntos de `MTUOC-segmenter` (`candidate_break_points - non_break_points`) con soporte para expresiones regulares Unicode (`regex`).
- **Autoalineación semántica con LaBSE (en dos pasadas):**
  - **Primera pasada:** Programación dinámica para emparejamientos **1:1**, fusiones **2:1** / **1:2** e inserciones/omisiones **1:0** / **0:1**.
  - **Segunda pasada (solo si quedan huecos):** *Look-ahead* inteligente que resuelve fusiones complejas **1:3, 1:4, 3:1 y 4:1** solo donde hayan quedado celdas sin alinear.
- **Alineación multilingüe (`MultiText2TMX`):** Añade todos los documentos que quieras, elige un idioma **Pivot**, alinéalos todos a la vez (propagando automáticamente las fusiones y los IDs de párrafo) y revísalos de dos en dos con **`Left view`** y **`Right view`**.
- **Control de calidad con `Rescore`:**
  - Verifica el **idioma detectado** de **cada segmento y cada párrafo** con el detector seleccionado en `Config`.
  - Calcula la **similitud coseno LaBSE** entre origen y destino (en `Bitext2TMX`) o de cada idioma respecto al **pivot** seleccionado (en `MultiText2TMX`).
  - Muestra los resultados en tiempo real en la tabla principal (`SLang`, `TLang`, `Sim` / `LLang`, `RLang`, `RSim`).
  - En `MultiText2TMX`, puedes cambiar el **`Pivot`** después de hacer un `Rescore` y volverlo a ejecutar para recalcular todas las similitudes respecto al nuevo pivot.
- **Exportación en dos niveles (segmentos y párrafos) y reapertura de proyectos:**
  - **CSV (UTF-8):** Al exportar como `nombre.csv`, genera automáticamente dos archivos: **`nombre-seg.csv`** (alineación por segmentos) y **`nombre-para.csv`** (alineación reconstruida por párrafos).
  - **Excel (`.xlsx` con `openpyxl`) y LibreOffice/OpenOffice Calc (`.ods` con `odfpy`):** Genera un único archivo con dos pestañas: **`Segments`** y **`Paragraphs`**.
  - Si se ha ejecutado **`Rescore`**, ambas salidas incluyen automáticamente las columnas de idioma detectado y similitud coseno.
  - **Abrir proyectos guardados:** Tanto `Bitext2TMX` como `MultiText2TMX` permiten volver a abrir archivos **`.csv`**, **`.xlsx`** y **`.ods`** con **`Open CSV/XLSX/ODS`** para continuar trabajando en una alineación.
  - **TMX 1.4** (UTF-8) compatible con OmegaT, Trados Studio, MemoQ y otras herramientas TAO.
- **Botón `Close / New`:** Limpia el proyecto actual para empezar uno nuevo desde cero manteniendo los modelos de **LaBSE** y **FastText** cargados en memoria.

### 🚀 Cómo funciona `Bitext2TMX` (2 documentos)
1. *(Opcional)* Ve a la pestaña **`Config`** para elegir el detector de idioma (`langdetect` o `fasttext` + ruta a `lid.176.bin`) y el archivo SRX (`segment.srx` por defecto).
2. Pulsa **`Open files`** y selecciona el archivo de **origen** y el de **destino** (`.txt`, `.docx` o `.odt`), o **`Open CSV/XLSX/ODS`** para retomar un proyecto guardado.
3. Verifica (y si hace falta modifica manualmente) los idiomas detectados en `Source lang` y `Target lang`.
4. Pulsa **`Auto-align (LaBSE)`** para reordenar y fusionar automáticamente las filas.
5. Revisa y ajusta manualmente con `Join with next`, `Split at cursor`, `Insert blank`, `Delete & shift up`, `Apply text`, `Undo`, `Delete row` o `Remove empty rows`.
6. *(Opcional)* Pulsa **`Rescore`** para verificar el idioma y la similitud coseno de cada segmento y párrafo.
7. Guarda el resultado con **`Save TMX`** o **`Export CSV/XLSX/ODS`** (genera los niveles de segmentos y párrafos).
8. Pulsa **`Close / New`** cuando quieras empezar un nuevo proyecto desde cero.

### 🌐 Cómo funciona `MultiText2TMX` (N documentos)
1. *(Opcional)* Ve a la pestaña **`Config`** para elegir el detector de idioma (`langdetect` o `fasttext` + ruta a `lid.176.bin`) y el archivo SRX.
2. Pulsa **`Add document(s)...`** para añadir dos o más documentos a la lista (o **`Open CSV/XLSX/ODS`** para retomar un proyecto multilingüe).
3. Si necesitas cambiar el idioma detectado de algún documento, selecciónalo y pulsa **`Change lang...`** (o haz doble clic en él).
4. Elige qué documento hará de anclaje en el desplegable **`Pivot (alignment anchor)`**.
5. Pulsa **`Auto-align ALL (LaBSE)`** para alinear todos los idiomas contra el *pivot* manteniendo sincronizados tanto los segmentos como los párrafos.
6. Usa **`Left view`** y **`Right view`** para elegir qué par de idiomas quieres revisar o editar en cada momento.
7. *(Opcional)* Pulsa **`Rescore`** para verificar el idioma y la similitud coseno de cada segmento y párrafo respecto al *pivot* seleccionado.
8. Guarda el resultado con **`Save TMX`** (TMX 1.4 multilingüe) o **`Export CSV/XLSX/ODS`**.

### 🛠️ Requisitos, ejecución desde el código fuente y compilación
- **Python 3.10 o superior** (recomendado 3.11) con `tkinter` incluido.

```bash
# Dependencias básicas (detección con langdetect y segmentación SRX)
pip install langdetect regex

# Dependencia opcional para detección de idioma con FastText (compatible con NumPy 2.x)
pip install fasttext-wheel

# Dependencias para la autoalineación y el Rescore con LaBSE
pip install sentence-transformers numpy

# Dependencias para exportar e importar Excel (.xlsx) y LibreOffice/OpenOffice Calc (.ods)
pip install openpyxl odfpy

# Ejecutar las aplicaciones
python bitext2tmx.py
python multitext2tmx.py

# Generar los ejecutables con PyInstaller (modo onedir con carpeta _internal)
pip install pyinstaller
python -m PyInstaller --clean bitext2tmx.spec
python -m PyInstaller --clean multitext2tmx.spec
```
