# Bitext2TMX & MultiText2TMX (Python Edition)

[![Català](https://img.shields.io/badge/Idioma-Català-blue)](#català)
[![English](https://img.shields.io/badge/Language-English-red)](#english)
[![Español](https://img.shields.io/badge/Idioma-Español-green)](#español)

---

<a name="català"></a>
## 1. Català

Aquest repositori conté dues eines modernes, lleugeres i multiplataforma per alinear textos paral·lels i generar memòries de traducció en format **TMX 1.4** (i fulls de càlcul):

* **`Bitext2TMX`**: Eina clàssica per alinear **dos documents** (origen i destí), dissenyada com a alternativa directa a la versió en Java (`bitext2tmx`).
* **`MultiText2TMX`**: Versió multilingüe per alinear **qualsevol nombre de documents alhora** (3, 4, 5 o més idiomes) a partir d'un idioma *pivot*, amb revisió per parelles i exportació a **TMX, CSV, Excel (`.xlsx`) i LibreOffice/OpenOffice Calc (`.ods`)**.

### 📥 Descàrrega d'executables (Releases)
No cal tenir Python instal·lat per fer servir els programes. Pots descarregar les versions executables llestes per executar des de la secció de **[Releases]** d'aquest repositori (distribucions en mode carpeta amb `_internal` per a un arrencament instantani):
- **Windows:** `Bitext2TMX.exe` / `MultiText2TMX.exe` (mantingues la carpeta `_internal` al seu costat).
- **macOS:** `Bitext2TMX.app` / `MultiText2TMX.app`
- **Linux:** Binaris `Bitext2TMX` / `MultiText2TMX` (si cal, dona permisos d'execució amb `chmod +x`).

### ✨ Característiques principals
- **Suport natiu de documents:** Obre directament fitxers de text pla (`.txt`), Microsoft Word (`.docx`) i LibreOffice/OpenOffice (`.odt`) sense dependències externes.
- **Detecció automàtica d'idioma:** En obrir els documents, l'aplicació detecta automàticament els idiomes (`langdetect`).
- **Segmentació avançada amb SRX:** Utilitza un motor SRX 2.0 basat en l'algorisme de diferència de conjunts de `MTUOC-segmenter` (`candidate_break_points - non_break_points`) amb suport per a expressions regulars Unicode (`regex`).
  - **Per defecte:** Porta integrat el fitxer `segment.srx` amb regles per a desenes d'idiomes (català, anglès, castellà, francès, alemany, italià, rus, polonès, etc.).
  - **Selecció d'SRX personalitzat:** Pots carregar el teu propi fitxer de regles en qualsevol moment des del botó **`Load SRX...`** o el menú **`File → Load SRX file...`**.
- **Autoalineació semàntica amb LaBSE (en dues passades):**
  - **Primera passada:** Programació dinàmica per a emparellaments **1:1**, fusions **2:1** / **1:2** i insercions/omissions **1:0** / **0:1**.
  - **Segona passada (només si queden buits):** *Look-ahead* intel·ligent que resol fusions complexes **1:3, 1:4, 3:1 i 4:1** només allà on han quedat cel·les sense alinear.
- **Alineació multilingüe (`MultiText2TMX`):** Afegeix tots els documents que vulguis, tria un idioma **Pivot**, alinea'ls tots alhora (propagant automàticament les fusions i eliminant les files buides en totes les llengües) i revisa'ls de dos en dos amb els desplegables **`Left view`** i **`Right view`**.
- **Exportació versàtil:**
  - **TMX 1.4** (UTF-8) compatible amb OmegaT, Trados Studio, MemoQ i altres eines TAO.
  - **CSV (UTF-8)**, **Excel (`.xlsx`)** i **OpenOffice/LibreOffice Calc (`.ods`)** (a `MultiText2TMX`).

### 🚀 Com funciona `Bitext2TMX` (2 documents)
1. Prem **`Open files`** i selecciona el fitxer d'**origen** i el de **destí** (`.txt`, `.docx` o `.odt`).
2. Verifica els idiomes detectats i, si cal, prem **`Load SRX...`** per carregar un altre fitxer de regles.
3. Prem **`Auto-align (LaBSE)`** per reordenar i fusionar automàticament les files.
4. Revisa i ajusta manualment amb `Join with next`, `Split at cursor`, `Insert blank`, `Delete & shift up`, `Apply text`, `Undo`, `Delete row` o `Remove empty rows`.
5. Prem **`Save TMX`** per desar el resultat.

### 🌐 Com funciona `MultiText2TMX` (N documents)
1. Prem **`Add document(s)...`** per afegir dos o més documents a la llista (pots seleccionar-ne diversos alhora).
2. Tria quin document farà d'ancoratge al desplegable **`Pivot (alignment anchor)`**.
3. Prem **`Auto-align ALL (LaBSE)`**. El programa alinearà tots els idiomes contra el *pivot*, propagarà les fusions/insercions a tota la matriu i netejarà automàticament les files buides en totes les llengües.
4. Fes servir **`Left view`** i **`Right view`** per escollir quina parella d'idiomes vols revisar o editar en cada moment.
5. Desa el resultat amb **`Save TMX`** (TMX 1.4 multilingüe) o **`Export CSV/XLSX/ODS`**.

### 🛠️ Execució des del codi font i compilació
```bash
# Dependències bàsiques
pip install langdetect regex

# Dependències per a l'autoalineació amb LaBSE
pip install sentence-transformers numpy

# Dependència opcional per exportar a Excel (.xlsx) a MultiText2TMX
pip install openpyxl

# Executar les aplicacions
python bitext2tmx.py
python multitext2tmx.py

# Generar els executables amb PyInstaller (mode onedir amb carpeta _internal)
pip install pyinstaller
python -m PyInstaller --clean bitext2tmx.spec
python -m PyInstaller --clean multitext2tmx.spec
