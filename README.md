# SIMO Job-Offer Scraper \| Extractor de ofertas de empleo de SIMO

**English / Español** · Python · Selenium · Pandas · OpenDocument
Spreadsheet (`.ods`)

------------------------------------------------------------------------

## English

### 1. Overview

This project is a Python web-scraping script designed to collect
information displayed in the **SIMO (Sistema de apoyo para la Igualdad,
el Mérito y la Oportunidad)** public employment-offer interface of
Colombia's **Comisión Nacional del Servicio Civil (CNSC)**.

The script opens the SIMO job-offer page in Google Chrome, reads the
number of pages exposed by the pagination control, iterates through the
job cards on each page, expands each card when possible, and extracts
selected fields. At the end, it writes the collected data to an
OpenDocument spreadsheet named `Simo.ods` in the current working
directory.

> **Important:** This README documents the behavior and limitations of
> the supplied script. It does not certify that the current SIMO website
> still uses the same HTML structure or that the script will run
> successfully against the live site. The page's DOM, pagination,
> labels, and access requirements may change.

### 2. What the script collects

The script creates the following columns, in this order:

  -----------------------------------------------------------------------
  Column                              Description
  ----------------------------------- -----------------------------------
  `nivel`                             Employment level, as displayed by
                                      SIMO.

  `denominacion`                      Job title or position name.

  `grado`                             Employment grade.

  `codigo`                            Employment code.

  `numeroOpec`                        OPEC vacancy/offer identifier.

  `asignacionSalarial`                Salary allocation or salary amount
                                      displayed by the page.

  `convocatoria`                      Recruitment process / call
                                      information.

  `cierreDeInscripciones`             Registration closing information.

  `totalDeVacantes`                   Total number of vacancies shown for
                                      the offer.

  `estudios`                          Education requirement extracted
                                      from the expanded offer details.

  `experiencia`                       Experience requirement extracted
                                      from the expanded offer details.
  -----------------------------------------------------------------------

The original code also defines an XPath for a salary-validity field
(`vigenciaSalarial`), but it does **not** extract that field or include
it in the output.

If an individual field cannot be found, the script appends the string
`0` for that field. This is a fallback value, not proof that the actual
value is zero or that the offer has no such requirement.

### 3. Output

-   **File name:** `Simo.ods`
-   **Format:** OpenDocument Spreadsheet (`.ods`)
-   **Location:** The current working directory from which the script is
    launched.
-   **Writer:** `pandas.DataFrame.to_excel()` with the `odf` engine.
-   **Index:** Not written.

The output is intended to be opened with LibreOffice Calc or another
application that supports ODS files.

The lists are initialized with descriptive strings such as
`nivel del empleo` and `numero opec`. Because the script builds the
DataFrame directly from those lists, these strings become the **first
data row**, not actual DataFrame column headers. The resulting
spreadsheet therefore has default numeric column labels unless a later
version explicitly supplies `columns=` or promotes the first row to
headers.

### 4. How the script works

1.  Records the start time using `time.time()`.
2.  Starts a Chrome WebDriver session with `webdriver.Chrome()`.
3.  Navigates to `https://simo.cnsc.gov.co/#ofertaEmpleo`.
4.  Creates a `WebDriverWait` with a 10-second timeout.
5.  Builds the output path using the current working directory.
6.  Reads the text of the pagination element selected by the configured
    XPath and converts it to an integer to determine the page-loop
    range.
7.  For every page in that range, iterates over ten card positions (`0`
    through `9`).
8.  Builds absolute XPath expressions for each card and its fields.
9.  Attempts to read the employment data. Most field lookups use
    `try/except`; failed lookups append `0`.
10. Attempts to click the card's details/heading button so that the
    education and experience fields become available.
11. Attempts to move to the next page using one pagination XPath, then
    falls back to another XPath.
12. Builds a Pandas DataFrame and writes the ODS file.
13. On the normal completion path, closes the browser with
    `driver.quit()` and prints the output path and elapsed time.

### 5. Requirements

-   Python 3.9 or later is recommended.
-   Google Chrome or a compatible Chromium-based browser.
-   A ChromeDriver version compatible with the installed browser, unless
    the installed Selenium version can manage the driver automatically
    in the environment.
-   Internet access to reach the SIMO public interface.
-   Python packages:
    -   `selenium`
    -   `pandas`
    -   `odfpy`

### 6. Installation

Create and activate a virtual environment.

**Linux / macOS**

``` bash
python3 -m venv .venv
source .venv/bin/activate
```

**Windows PowerShell**

``` powershell
py -m venv .venv
.venv\Scripts\Activate.ps1
```

Install the dependencies:

``` bash
python -m pip install --upgrade pip
python -m pip install selenium pandas odfpy
```

Check the installed versions:

``` bash
python --version
python -m pip show selenium pandas odfpy
```

Install Google Chrome or Chromium and ensure that Selenium can start a
compatible browser driver. Driver management depends on the Selenium
version and local environment; if automatic management is unavailable,
install a compatible ChromeDriver and make it accessible through `PATH`.

### 7. Running the script

Save the Python code in a file, for example:

``` text
simo_scraper.py
```

Run it from the directory in which you want the spreadsheet to be
created:

``` bash
python simo_scraper.py
```

The expected output filename is:

``` text
Simo.ods
```

The script prints item numbers while iterating and, at the end of normal
execution, prints the generated file path and elapsed time.

**Browser behavior:** the supplied code does not configure headless
mode. Chrome is expected to open visibly. Do not close the browser
manually while the script is running.

### 8. Configuration and selectors

The target page is currently hard-coded:

``` python
driver.get('https://simo.cnsc.gov.co/#ofertaEmpleo')
```

The script relies on absolute or deeply nested XPath selectors. Examples
include:

``` python
//*[@id="dgrid_0"]/div[4]/div/div[2]/span[3]/span[3]
```

and card paths rooted at:

``` text
/html/body/div[4]/div/div/div[2]/div/div/div[2]/div[4]/
div/div[1]/div[3]/div[2]/div/div[n]
```

These selectors are tightly coupled to the current page structure. A
layout change, inserted container, different result count, or modified
pagination component can make them point to the wrong element or fail
entirely.

The code assumes ten offer cards per page and uses card positions 1--10.
It does not dynamically count the cards actually present on a page.

### 9. Known limitations and issues in the supplied version

The following points are important when interpreting results or
maintaining the script:

1.  **Fragile absolute XPath selectors.** The script depends on a
    specific DOM hierarchy. Prefer stable IDs, attributes, semantic
    selectors, or relative XPath expressions where available.
2.  **Fixed page size.** The inner loop always processes ten positions.
    A page with fewer than ten cards may produce missing-field
    placeholders; a page with a different page size may be incompletely
    processed.
3.  **Pagination value is not independently validated.** The script
    reads a text value from an XPath that is also used in the pagination
    logic. If the selected element does not contain a plain integer,
    `int(numberOfPages)` will fail.
4.  **Pagination may change.** The next-page control is attempted
    through two hard-coded XPath expressions. Changes to the SIMO
    pagination widget may stop navigation.
5.  **`staleness_of()` may not detect a page change.** A pagination
    click may update the results in place without replacing the clicked
    element. Conversely, the script does not explicitly wait for the
    next page's first card or page indicator to change.
6.  **Broad exception handling hides diagnostic information.** Bare
    `except:` blocks catch many different errors and replace them with
    `0` or continue silently. This makes it difficult to distinguish a
    genuinely empty field from a selector failure, timeout, or website
    error.
7.  **The fallback value `0` is ambiguous.** It can mean "not found,"
    "not loaded," "selector changed," or a genuine displayed zero. A
    future version should use an empty value or `None` and ideally add
    an extraction-status/error column.
8.  **The details button is clicked after reading the summary fields.**
    The code assumes that clicking the heading expands the correct card
    and makes the education and experience elements available at the
    specified paths.
9.  **Only two detail fields are collected.** The defined
    `vigenciaSalarial` XPath is unused, and other information that may
    be present in the offer is not collected.
10. **The first list values are not configured as DataFrame headers.**
    They are written as the first row of data. Explicit column names
    should be passed to `DataFrame`.
11. **No deduplication is performed.** If pagination behaves
    unexpectedly or the same offer appears more than once, duplicate
    records may be written.
12. **No checkpoint or incremental save exists.** In the normal path,
    the final spreadsheet is written after the page loop. An unexpected
    exception or interruption before that point can lose the collected
    in-memory data.
13. **The browser is not protected by `finally`.** If an unhandled
    exception occurs, `driver.quit()` may not execute and the browser
    process may remain open.
14. **No logging or run metadata is saved.** The script prints progress
    and elapsed time but does not record the run date, page number,
    errors, or source URL in the output.
15. **The output may be overwritten.** Running the script again in the
    same directory writes to `Simo.ods` again.
16. **The `time` import is used for elapsed-time measurement.** It is
    not used to implement rate limiting or deliberate pauses between
    requests.

### 10. Data quality and interpretation

The spreadsheet should be treated as a convenience copy of information
displayed by SIMO, not as an authoritative or legally certified record.

-   Verify important vacancy details directly on the official SIMO/CNSC
    platform.
-   Interpret `0` as "the script did not retrieve a value" unless
    independently verified.
-   Check for missing, duplicated, truncated, or shifted values before
    sorting, filtering, or making decisions.
-   Salary, registration dates, vacancy counts, education requirements,
    and experience requirements can change or be subject to the specific
    recruitment process.
-   Preserve the original output if it is needed for later comparison,
    and record when the extraction was performed.

### 11. Responsible use

Use this script only in a manner consistent with the SIMO/CNSC website's
applicable terms, access rules, and policies.

-   Prefer publicly accessible information and ordinary user-level
    access.
-   Do not attempt to bypass authentication, access controls, CAPTCHAs,
    rate limits, or other technical restrictions.
-   Avoid excessive request frequency. If the website becomes slow or
    returns errors, stop and investigate rather than increasing traffic.
-   Do not use the collected data to misrepresent vacancies or publish
    personal data.
-   Respect applicable Colombian law and the rights and policies of the
    website operator.
-   This project is independent and is not an official CNSC or SIMO
    product. It is not affiliated with, endorsed by, or supported by the
    CNSC.

### 12. Troubleshooting

  --------------------------------------------------------------------------
  Symptom                    Possible cause          Suggested check
  -------------------------- ----------------------- -----------------------
  Chrome does not start      Browser/driver mismatch Update Selenium and
                             or driver unavailable   verify
                                                     Chrome/ChromeDriver
                                                     compatibility.

  `NoSuchElementException`   XPath no longer matches Inspect the live DOM
                             the page                and update the
                                                     selector.

  `TimeoutException`         Element did not become  Check connectivity and
                             clickable within 10     inspect the element;
                             seconds, page is slow,  adjust waits only after
                             or selector is invalid  confirming the
                                                     selector.

  `ValueError` at            Pagination text is not  Inspect the selected
  `int(numberOfPages)`       an integer              element's text and
                                                     parse the actual page
                                                     count.

  Only some records are      Fixed ten-card          Count the cards
  populated                  assumption, loading     dynamically and wait
                             delay, or changed card  for the results
                             layout                  container.

  Education/experience are   Card did not expand or  Verify the expand
  `0`                        detail XPath changed    button and inspect the
                                                     expanded card DOM.

  ODS file cannot be written `odfpy` missing, file   Install `odfpy`, close
                             open/locked, or path    the spreadsheet
                             permissions             application, and check
                                                     directory permissions.

  Output has no meaningful   Header labels were      Supply explicit
  header row                 inserted as list        DataFrame column names
                             elements                instead of storing
                                                     labels in the data
                                                     lists.
  --------------------------------------------------------------------------

### 13. Suggested improvements for a future version

A more robust version could:

-   Replace absolute XPath expressions with stable selectors and
    card-relative lookups.
-   Locate the results container and dynamically count cards on each
    page.
-   Wait for a page indicator or card content change after pagination.
-   Use explicit, narrowly scoped exception handling and log the error
    details.
-   Represent missing values as `None`/empty cells rather than `0`.
-   Define DataFrame column names explicitly.
-   Extract the salary-validity field if it is required and its selector
    is verified.
-   Save a checkpoint after each page or use an incremental CSV/ODS
    strategy.
-   Use `try/finally` to guarantee `driver.quit()`.
-   Record extraction timestamp, source page, page number, and
    extraction status.
-   Detect duplicate OPEC identifiers and report them.
-   Add command-line options for output path, wait timeout, and headless
    execution.
-   Add tests for parsing and data normalization independently of the
    live website.

These are recommendations for future development; they are **not**
features implemented by the supplied script.

### 14. Repository contents

A minimal repository could be organized as follows:

``` text
simo-job-offer-scraper/
├── README.md
├── simo_scraper.py
├── requirements.txt
├── .gitignore
└── LICENSE
```

Example `requirements.txt`:

``` text
selenium
pandas
odfpy
```

Example `.gitignore`:

``` gitignore
.venv/
__pycache__/
*.py[cod]
Simo.ods
*.log
.DS_Store
```

Only add a `LICENSE` file after choosing a license and confirming that
you have the right to license the code. A repository without a license
is not automatically open source.

### 15. Disclaimer

This software is provided "as is", without warranty of any kind. The
user is responsible for verifying extracted information, ensuring
compliance with the website's terms and applicable law, and deciding
whether the data is suitable for their intended use. Website changes may
cause the script to stop working or produce incomplete results.

------------------------------------------------------------------------

## Español

### 1. Descripción general

Este proyecto contiene un script de extracción de datos web (*web
scraping*) escrito en Python. Su propósito es recopilar información que
aparece en la interfaz pública de ofertas de empleo de **SIMO (Sistema
de apoyo para la Igualdad, el Mérito y la Oportunidad)**, plataforma de
la **Comisión Nacional del Servicio Civil (CNSC)** de Colombia.

El programa abre la página de ofertas de empleo de SIMO en Google
Chrome, consulta el texto de un elemento de paginación para determinar
el número de páginas, recorre las tarjetas de empleo, intenta desplegar
los detalles de cada oferta y extrae un conjunto de campos. Finalmente,
guarda los datos recopilados en un archivo de hoja de cálculo
OpenDocument llamado `Simo.ods`, ubicado en el directorio desde el cual
se ejecuta el programa.

> **Importante:** este documento describe el comportamiento del código
> suministrado. No certifica que la estructura HTML actual de SIMO siga
> siendo la misma ni que el script continúe funcionando sin
> modificaciones. La página, sus selectores, la paginación y las
> condiciones de acceso pueden cambiar.

### 2. Información recopilada

El script construye las siguientes columnas, en este orden:

  -----------------------------------------------------------------------
  Campo                               Descripción
  ----------------------------------- -----------------------------------
  `nivel`                             Nivel del empleo, según lo muestra
                                      SIMO.

  `denominacion`                      Denominación o nombre del empleo.

  `grado`                             Grado del empleo.

  `codigo`                            Código del empleo.

  `numeroOpec`                        Identificador OPEC de la oferta o
                                      vacante.

  `asignacionSalarial`                Asignación o valor salarial que
                                      muestra la página.

  `convocatoria`                      Información de la convocatoria o
                                      proceso de selección.

  `cierreDeInscripciones`             Información sobre el cierre de
                                      inscripciones.

  `totalDeVacantes`                   Número total de vacantes que
                                      muestra la oferta.

  `estudios`                          Requisito de estudios extraído de
                                      los detalles desplegados.

  `experiencia`                       Requisito de experiencia extraído
                                      de los detalles desplegados.
  -----------------------------------------------------------------------

El código original también define un XPath para un campo denominado
`vigenciaSalarial`, pero **no lo extrae ni lo incorpora al archivo de
salida**.

Cuando el programa no encuentra un campo, agrega el texto `0`. Este
valor es un indicador de recuperación fallida o de campo no localizado;
no demuestra que el valor real sea cero ni que la oferta carezca de ese
requisito.

### 3. Archivo de salida

-   **Nombre:** `Simo.ods`
-   **Formato:** hoja de cálculo OpenDocument (`.ods`).
-   **Ubicación:** directorio de trabajo actual desde el que se ejecuta
    el script.
-   **Generación:** `pandas.DataFrame.to_excel()` con el motor `odf`.
-   **Índice:** no se incluye en el archivo.

El archivo está pensado para abrirse con LibreOffice Calc u otra
aplicación compatible con ODS.

Las listas se inicializan con textos descriptivos como
`nivel del empleo` y `numero opec`. Como el DataFrame se construye
directamente a partir de esas listas, dichos textos quedan en la
**primera fila de datos**, no como encabezados reales de las columnas.
Por tanto, la hoja puede mostrar encabezados numéricos predeterminados.
Una versión posterior debería definir explícitamente `columns=` o
convertir esa primera fila en encabezados.

### 4. Funcionamiento paso a paso

1.  Registra el instante inicial mediante `time.time()`.
2.  Inicia una sesión de Chrome mediante `webdriver.Chrome()`.
3.  Abre `https://simo.cnsc.gov.co/#ofertaEmpleo`.
4.  Crea una espera explícita (`WebDriverWait`) con un límite de 10
    segundos.
5.  Construye la ruta del archivo de salida a partir del directorio de
    trabajo actual.
6.  Lee el texto del elemento de paginación indicado por el XPath
    configurado e intenta convertirlo en un entero para determinar el
    rango del ciclo de páginas.
7.  Para cada página, recorre diez posiciones de tarjetas (`0` a `9`).
8.  Construye expresiones XPath para cada tarjeta y para los campos que
    desea extraer.
9.  Intenta recuperar los datos generales del empleo. La mayoría de las
    búsquedas están dentro de bloques `try/except`; si fallan, se agrega
    `0`.
10. Intenta pulsar el botón de encabezado o detalles de la tarjeta para
    desplegar la información de estudios y experiencia.
11. Intenta pasar a la página siguiente mediante un XPath y, si falla,
    utiliza un segundo XPath alternativo.
12. Construye un DataFrame de Pandas y escribe el archivo ODS.
13. En la ruta normal de ejecución, cierra Chrome mediante
    `driver.quit()` e imprime la ubicación del archivo y el tiempo
    transcurrido.

### 5. Requisitos

-   Se recomienda Python 3.9 o posterior.
-   Google Chrome o un navegador Chromium compatible.
-   Una versión de ChromeDriver compatible con el navegador, salvo que
    la versión de Selenium instalada pueda gestionar el controlador
    automáticamente en el entorno.
-   Conexión a Internet para acceder a la interfaz pública de SIMO.
-   Paquetes de Python:
    -   `selenium`
    -   `pandas`
    -   `odfpy`

### 6. Instalación

Se recomienda crear un entorno virtual.

**Linux / macOS**

``` bash
python3 -m venv .venv
source .venv/bin/activate
```

**Windows PowerShell**

``` powershell
py -m venv .venv
.venv\Scripts\Activate.ps1
```

Instala las dependencias:

``` bash
python -m pip install --upgrade pip
python -m pip install selenium pandas odfpy
```

Comprueba las versiones instaladas:

``` bash
python --version
python -m pip show selenium pandas odfpy
```

Instala Google Chrome o Chromium y verifica que Selenium pueda iniciar
un controlador compatible. La gestión del controlador depende de la
versión de Selenium y del entorno. Si no está disponible la gestión
automática, instala una versión compatible de ChromeDriver y asegúrate
de que sea accesible mediante `PATH`.

### 7. Ejecución

Guarda el código Python en un archivo, por ejemplo:

``` text
simo_scraper.py
```

Ejecuta el programa desde el directorio donde deseas generar la hoja de
cálculo:

``` bash
python simo_scraper.py
```

El nombre esperado del archivo es:

``` text
Simo.ods
```

Durante la ejecución se imprimen los números de los elementos
procesados. Si el programa termina por la ruta normal, también muestra
la ruta del archivo generado y el tiempo transcurrido.

**Comportamiento del navegador:** el código suministrado no activa el
modo *headless*. Se espera que Chrome se abra de forma visible. No
cierres manualmente la ventana mientras el programa se encuentre en
ejecución.

### 8. Configuración y selectores

La dirección de la página está escrita directamente en el código:

``` python
driver.get('https://simo.cnsc.gov.co/#ofertaEmpleo')
```

El programa depende de selectores XPath absolutos o profundamente
anidados. Un ejemplo es:

``` python
//*[@id="dgrid_0"]/div[4]/div/div[2]/span[3]/span[3]
```

Las rutas de las tarjetas parten de una estructura similar a:

``` text
/html/body/div[4]/div/div/div[2]/div/div/div[2]/div[4]/
div/div[1]/div[3]/div[2]/div/div[n]
```

Estos selectores están estrechamente ligados a la estructura HTML de la
página. Si se agrega un contenedor, cambia el diseño, se modifica la
paginación o cambia la cantidad de resultados, los selectores pueden
dejar de encontrar los elementos o apuntar a otros.

El código supone que hay diez tarjetas por página y recorre las
posiciones 1 a 10. No calcula dinámicamente cuántas tarjetas están
presentes.

### 9. Limitaciones y problemas conocidos de la versión suministrada

Los siguientes puntos deben tenerse en cuenta al interpretar los
resultados o mantener el programa:

1.  **Selectores XPath absolutos y frágiles.** El programa depende de
    una jerarquía DOM específica. Cuando sea posible, conviene utilizar
    identificadores, atributos estables, selectores semánticos o XPath
    relativos.
2.  **Cantidad fija de tarjetas.** El ciclo interno siempre procesa diez
    posiciones. Si una página contiene menos de diez tarjetas, pueden
    aparecer valores faltantes; si contiene una cantidad diferente, la
    extracción puede quedar incompleta.
3.  **El valor de paginación no se valida de forma independiente.** El
    programa lee el texto de un XPath que también interviene en la
    lógica de paginación. Si el elemento no contiene un entero,
    `int(numberOfPages)` puede generar un error.
4.  **La paginación puede cambiar.** El programa intenta utilizar dos
    XPath fijos para avanzar. Un cambio en el componente de paginación
    puede impedir la navegación.
5.  **`staleness_of()` no garantiza detectar el cambio de página.** El
    clic puede actualizar los resultados sin reemplazar el elemento
    pulsado. Además, el código no espera explícitamente a que cambie el
    indicador de página o la primera tarjeta.
6.  **El manejo genérico de excepciones oculta información.** Los
    bloques `except:` capturan errores de distinta naturaleza y, en
    muchos casos, agregan `0` o continúan silenciosamente. Así es
    difícil diferenciar un campo realmente vacío de un selector
    incorrecto, un tiempo de espera agotado o un error del sitio.
7.  **El valor `0` es ambiguo.** Puede significar "no encontrado", "no
    cargado", "selector modificado" o un cero real mostrado por SIMO.
    Una versión futura debería usar `None` o una celda vacía y,
    preferiblemente, registrar el estado o error de extracción.
8.  **El botón de detalles se pulsa después de leer el resumen.** El
    código supone que ese clic despliega la tarjeta correcta y permite
    localizar los campos de estudios y experiencia mediante las rutas
    indicadas.
9.  **Solo se extraen dos campos de detalle.** El XPath de
    `vigenciaSalarial` está definido pero no se utiliza. Tampoco se
    recopila otra información que pueda aparecer en la oferta.
10. **Los textos iniciales no son encabezados del DataFrame.** Se
    almacenan como elementos de las listas y terminan en la primera fila
    de datos. Se deberían definir los nombres de las columnas
    explícitamente.
11. **No se eliminan duplicados.** Si la paginación se comporta de forma
    inesperada o una oferta aparece más de una vez, el archivo puede
    contener registros repetidos.
12. **No hay guardado incremental ni puntos de recuperación.** En la
    ruta normal, el archivo final se escribe después del ciclo de
    páginas. Una excepción no controlada o una interrupción previa puede
    hacer que se pierdan los datos que solo estaban en memoria.
13. **El cierre del navegador no está protegido por `finally`.** Si
    ocurre una excepción no controlada, `driver.quit()` podría no
    ejecutarse y el proceso del navegador podría permanecer abierto.
14. **No se guarda un registro de ejecución.** El programa imprime el
    progreso y el tiempo total, pero no registra la fecha de extracción,
    la página, los errores ni la URL de origen dentro del archivo.
15. **El archivo de salida puede sobrescribirse.** Una nueva ejecución
    en el mismo directorio vuelve a escribir `Simo.ods`.
16. **La importación de `time` se utiliza para medir el tiempo
    transcurrido.** No se emplea para limitar la frecuencia de
    solicitudes ni para introducir pausas deliberadas entre accesos.

### 10. Calidad e interpretación de los datos

La hoja de cálculo debe considerarse una copia de conveniencia de la
información mostrada por SIMO, no un registro oficial, certificado ni
necesariamente actualizado.

-   Verifica directamente en la plataforma oficial de SIMO/CNSC
    cualquier dato importante de una vacante.
-   Interpreta `0` como "el script no logró recuperar el valor", salvo
    que se haya comprobado independientemente.
-   Revisa valores ausentes, duplicados, truncados o desplazados antes
    de ordenar, filtrar o tomar decisiones.
-   Los salarios, fechas de inscripción, cantidades de vacantes y
    requisitos de estudio o experiencia pueden cambiar o depender de las
    condiciones particulares de cada proceso de selección.
-   Conserva el archivo original si necesitas comparar resultados y
    registra la fecha en que se realizó la extracción.

### 11. Uso responsable

Utiliza este programa únicamente de una manera compatible con los
términos, las reglas de acceso y las políticas aplicables al sitio web
de SIMO/CNSC.

-   Limítate a información de acceso público y al uso ordinario de la
    plataforma.
-   No intentes evadir autenticación, controles de acceso, CAPTCHA,
    límites de frecuencia u otras restricciones técnicas.
-   Evita realizar solicitudes excesivas. Si el sitio se ralentiza o
    devuelve errores, detén la ejecución e investiga la causa en lugar
    de aumentar el tráfico.
-   No utilices los datos recopilados para falsear información de
    vacantes ni para publicar datos personales.
-   Respeta la legislación colombiana aplicable y los derechos y
    políticas del operador del sitio.
-   Este proyecto es independiente. No es un producto oficial de SIMO o
    de la CNSC, ni está afiliado, respaldado o mantenido por dicha
    entidad.

### 12. Solución de problemas

  --------------------------------------------------------------------------
  Síntoma                    Causa posible           Qué revisar
  -------------------------- ----------------------- -----------------------
  Chrome no inicia           Incompatibilidad entre  Actualizar Selenium y
                             navegador y             comprobar la
                             controlador, o          compatibilidad entre
                             controlador no          Chrome y ChromeDriver.
                             disponible              

  `NoSuchElementException`   El XPath ya no          Inspeccionar el DOM
                             corresponde a la página actual y actualizar el
                                                     selector.

  `TimeoutException`         El elemento no fue      Revisar la conexión e
                             clicable en 10          inspeccionar el
                             segundos, la página     elemento; aumentar el
                             está lenta o el         tiempo solo después de
                             selector es incorrecto  validar el selector.

  `ValueError` en            El texto de paginación  Inspeccionar el texto
  `int(numberOfPages)`       no es un entero         del elemento y obtener
                                                     correctamente el número
                                                     de páginas.

  Solo algunos registros     Suposición de diez      Contar las tarjetas
  tienen datos               tarjetas, demora de     dinámicamente y esperar
                             carga o cambio del      al contenedor de
                             diseño                  resultados.

  Estudios/experiencia       La tarjeta no se        Verificar el botón de
  aparecen como `0`          desplegó o cambió el    expansión e
                             XPath del detalle       inspeccionar el DOM
                                                     desplegado.

  No se puede escribir el    Falta `odfpy`, archivo  Instalar `odfpy`,
  ODS                        abierto/bloqueado o     cerrar la hoja de
                             permisos insuficientes  cálculo y revisar los
                                                     permisos del
                                                     directorio.

  La hoja no tiene           Los nombres de campos   Definir los nombres
  encabezados descriptivos   se guardaron como       mediante el argumento
                             primera fila            `columns` de DataFrame.
  --------------------------------------------------------------------------

### 13. Mejoras recomendadas para una versión futura

Una versión más robusta podría:

-   Sustituir los XPath absolutos por selectores estables y búsquedas
    relativas a cada tarjeta.
-   Localizar el contenedor de resultados y contar dinámicamente las
    tarjetas de cada página.
-   Esperar un cambio en el indicador de página o en el contenido de las
    tarjetas después de avanzar.
-   Utilizar excepciones específicas y registrar sus detalles.
-   Representar los valores faltantes mediante `None` o celdas vacías,
    en lugar de `0`.
-   Definir explícitamente los nombres de las columnas del DataFrame.
-   Extraer el campo de vigencia salarial si es necesario y se verifica
    su selector.
-   Guardar un punto de recuperación después de cada página o
    implementar una estrategia de guardado incremental.
-   Utilizar `try/finally` para garantizar la ejecución de
    `driver.quit()`.
-   Registrar la fecha y hora de extracción, página de origen, número de
    página y estado de cada extracción.
-   Detectar identificadores OPEC duplicados e informar de ellos.
-   Añadir opciones de línea de comandos para la ruta de salida, el
    tiempo de espera y la ejecución sin interfaz gráfica.
-   Probar la transformación y normalización de datos independientemente
    del sitio web en vivo.

Estas son propuestas para el desarrollo futuro; **no son funcionalidades
implementadas por el código suministrado**.

### 14. Estructura sugerida del repositorio

Una estructura mínima para GitHub podría ser:

``` text
simo-job-offer-scraper/
├── README.md
├── simo_scraper.py
├── requirements.txt
├── .gitignore
└── LICENSE
```

Ejemplo de `requirements.txt`:

``` text
selenium
pandas
odfpy
```

Ejemplo de `.gitignore`:

``` gitignore
.venv/
__pycache__/
*.py[cod]
Simo.ods
*.log
.DS_Store
```

Agrega un archivo `LICENSE` únicamente después de elegir una licencia y
confirmar que tienes derecho a licenciar el código. Un repositorio sin
licencia no se convierte automáticamente en software de código abierto.

### 15. Descargo de responsabilidad

Este software se proporciona "tal cual", sin garantías de ningún tipo.
El usuario es responsable de verificar la información extraída,
comprobar el cumplimiento de los términos del sitio web y de la
legislación aplicable, y determinar si los datos son adecuados para el
uso previsto. Los cambios en el sitio pueden hacer que el programa deje
de funcionar o genere resultados incompletos.

------------------------------------------------------------------------
