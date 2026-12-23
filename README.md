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
- Directament des de Meta / FastText: [https://dl.fbaipublicfiles.com/fasttext/supervised-models/lid.176.bin](https://dl.fbaipublicfiles.com/fasttext/supervised-models/lid.176.bin)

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
