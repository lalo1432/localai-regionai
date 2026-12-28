# LocalAI_DB y RegionAI_DB: actualización automática

Descarga las fuentes oficiales (INEGI, CONAPO, CONEVAL, IMSS, Banxico, SE y SECTUR) y arma dos Excel con fórmulas:

- `output/LocalAI_DB_2025.xlsx`: todos los municipios del catálogo de INEGI (2,478 en diciembre de 2026). La columna
  **Calificado por Fitch** dice Sí en los 89 de la base, que van primero, y No en los demás. Se puede filtrar.
  La pestaña **Empleo Salario** trae los puestos de trabajo y el salario promedio del IMSS en diciembre de cada año, desde 2016.
- `output/RegionAI_DB_2025.xlsx`: las 32 entidades más el Nacional, 2015–2025. La pestaña **ITAEE** trae el Indicador Trimestral
  de la Actividad Económica Estatal: crecimiento anual, por trimestre y acumulado, hasta el último trimestre publicado.

La pestaña **Geografía y Turismo** de LocalAI trae región, superficie, metrópoli, frontera, centro turístico y, desde 2020, ocupación
hotelera y llegada de turistas. La pestaña **Geografía** de RegionAI trae superficie, número de municipios, capital y frontera.

Los dos traen la pestaña **Rezago Social y EIC 2025** (INEGI): índice, grado y lugar de rezago social, sus 11 indicadores y 16
indicadores de la Encuesta Intercensal 2025. El color marca los datos que INEGI califica con precisión moderada o baja.

La pestaña **Validaciones** está oculta: clic derecho en cualquier pestaña > **Mostrar**. Ocultar no protege: quien reciba el
libro, o una herramienta de IA que lo lea, también puede verla.

Cada dato tiene su archivo crudo, URL, fecha y SHA256 (pestaña Fuentes) y su ubicación exacta (lineage).

**Este repositorio no contiene cifras ni tokens.** Solo trae el código, la lista de municipios calificados y la clasificación
geográfica fija (`referencia/`): el catálogo de municipios y cada cifra se descargan del sitio oficial al correr el script. Los tokens los pone cada quien en su computadora.

## 1. Instalar, una sola vez (Windows)

1. En GitHub: **Code > Download ZIP**. Descomprímelo en una carpeta tuya, No hace falta
   instalar git. **No la pongas dentro de OneDrive** (en muchas
   laptops de empresa, Escritorio y Documentos ya están ahí): la primera corrida baja unos 2.3 GB y OneDrive puede bloquear
   archivos mientras los sincroniza. Usa, por ejemplo, `C:\Users\tu_usuario\localai`.
2. Instala las librerías. En la carpeta donde está `actualizar.py`, escribe `cmd` en la barra de direcciones del
   Explorador, presiona Enter y corre:
   ```
   py -m pip install -r requirements.txt
   ```
   Si `py` no existe, usa `python`. Si la red bloquea `pip`, pide a TI que instale esas librerías.
3. Abre `actualizar.py` en IDLE y presiona **F5**. La primera vez crea el archivo `.env` y lo abre en el Bloc de notas.
4. Pega tus dos tokens, sin comillas, guarda y presiona **F5** otra vez. No hace falta ningún otro token:
   - INEGI: https://www.inegi.org.mx/app/desarrolladores/generatoken/Usuarios/token_Verify
   - Banxico: https://www.banxico.org.mx/SieAPIRest/service/v1/token

`.env` se queda en tu carpeta: git lo ignora, y los tokens no se escriben en el Excel, el manifiesto ni los logs.

## 2. Correrlo

Tienes cuatro formas, y todas hacen lo mismo:

- **IDLE**: File > Open > `actualizar.py`, luego **F5**.
- **Doble clic**: `ACTUALIZAR.bat`.
- **Botón en Excel**: un libro aparte que solo abre `ACTUALIZAR.bat`. Se crea una vez:
  1. En Excel, abre un libro en blanco y presiona **Alt+F11**. Luego **Archivo > Importar archivo** y elige `boton_excel.bas`.
  2. Abre el módulo importado, pon el cursor dentro de `PrepararPanel` y presiona **F5**. Aparecen los botones.
  3. Guarda el libro como **Libro de Excel habilitado para macros (.xlsm)** en la carpeta de `actualizar.py`.
- **Automático**: abre `programar_tarea.py` en IDLE y presiona F5, **una sola vez**.
  - Crea una tarea de Windows que revisa todos los días a las 08:00. Si la laptop estaba apagada, la corre al encenderla.
  - Para cambiar la hora o borrar la tarea, edita `HORA` o `ACCION` al inicio del archivo y vuelve a correrlo.
  - Si TI bloquea el Programador de tareas, crea un flujo programado en **Power Automate Desktop** que ejecute `ACTUALIZAR.bat`.

La primera corrida descarga todo (unos 2.3 GB, sobre todo los microdatos de la ENOE) y puede tardar cerca de una hora: solo el
IMSS toma unos 30 minutos, porque son 10 archivos grandes y su sitio es lento. Si se corta, vuelve a correrlo: lo ya descargado
no se repite. Después, cada revisión toma menos de un minuto y **solo rearma los libros si alguna fuente publicó algo nuevo**. Rearmarlos toma unos 10 minutos: son 2,478 municipios.

**Cierra LocalAI y RegionAI antes de actualizar.** Windows no deja reescribir un libro abierto: el script lo detecta, avisa y no
empieza. El botón de Excel los cierra por ti. Tampoco deja que corran dos actualizaciones a la vez. Si la laptop se apaga a media
corrida, la siguiente termina lo que faltó.

No edites los libros de `output/`: cada actualización los crea de nuevo. Trabaja en una copia.

Para rearmar aunque no haya novedades, cambia `MODO = "forzar"` al inicio de `actualizar.py`, o ejecuta
`ACTUALIZAR.bat --modo forzar`.

### Publicar en OneDrive (opcional)

Sirve para que otra herramienta, por ejemplo un asistente de IA, lea siempre la última versión con el mismo enlace.

1. Corre `actualizar.py` una vez: crea `publicar.txt`.
2. Escribe ahí la ruta completa de cada archivo **en la carpeta de OneDrive de tu computadora**, no el enlace de internet:
   ```
   LocalAI=C:\Users\tu_usuario\OneDrive - Empresa\AIPersona\LocalAI_DB.xlsx
   RegionAI=C:\Users\tu_usuario\OneDrive - Empresa\AIPersona\RegionAI_DB.xlsx
   ```
3. En OneDrive, marca esos dos archivos como **Mantener siempre en este dispositivo**.

Cómo funciona:

- Escribe **dentro** del archivo existente. No lo borra, no lo renombra ni crea otro, para que conserve su enlace.
- Solo publica un libro sin FALLAS y armado sin errores en las fuentes. Si algo falla, se queda la versión anterior.
- Si el archivo está abierto, lo reintenta en la siguiente corrida, aunque no haya novedades.
- La primera vez guarda en `output/historico/` una copia de lo que había.
- Los libros llevan guardado el resultado de cada fórmula, para que se puedan leer sin abrirlos en Excel.
- No edites los archivos publicados: la siguiente actualización los sobrescribe.
- El script escribe en tu disco; subirlo a la nube le toca a OneDrive, que debe estar abierto y con sesión iniciada.

## 3. Cómo se detecta la información nueva

| Fuente | Cómo |
|---|---|
| Banxico SIE (tipo de cambio, remesas) e INEGI BISE (ENOE) | Se vuelven a pedir por API y se compara la huella SHA256. Banxico devuelve las series en distinto orden en cada consulta, así que la comparación ignora el orden. |
| INEGI PIBE, ITAEE y ETEF (exportaciones) | La URL es fija y se compara el SHA256 del archivo. |
| SE, IED por entidad | Se lee la página de la SE y se toma el trimestre más reciente (`AAAA_nT_Flujos_EF_AC_*.xlsx`). |
| ENOE (informalidad TIL1) | Se prueba si INEGI ya publicó el trimestre siguiente de microdatos. La TIL1 de cada trimestre se calcula con ellos, porque INEGI no ofrece descarga directa de la serie por entidad; da lo mismo que su tabulado interactivo (Infolaboral). |
| IMSS, puestos y salario | Se busca en `datos.imss.gob.mx` el archivo de diciembre del último año terminado. Cuando aparece, se descarga y Empleo Salario crece un año, sin editar nada. Los diciembres ya descargados no se vuelven a pedir. |
| ILMM, Compendio DataTur, Pobreza INEGI | Se prueba si ya existe el archivo del año siguiente. |
| INEGI Rezago Social 2025 y catálogo de municipios | La URL es fija y se compara el SHA256 del archivo. |
| CONAPO, Censos Económicos 2024, EIC 2025, IMM 2020, CONEVAL 2020 | Son fijos. Su siguiente edición necesita una decisión metodológica, así que no se cambian solos. |

Cuando un archivo cambia, la versión anterior **no se borra**: la nueva se guarda como `nombre__AAAAMMDD.ext` y se
registra en `data/raw/MANIFEST.csv`. Además:

- Los libros anteriores se copian a `output/historico/`.
- La pestaña **Actualización** de cada libro muestra la edición vigente de cada fuente y la bitácora.

**Año nuevo.** Cuando INEGI publique el PIBE de 2026, la revisión lo avisa. Para agregarlo, añade 2026 a
`nacional.anios_regionai` y a `nacional.anios_local` en `config.yaml` y vuelve a correr. No se agrega solo porque cambia
la estructura de los libros.

**Notas.** Las cifras de la pestaña Notas se calculan en cada corrida con los datos descargados. Los textos que las
explican son generales y viven en `src/localai/build_nacional.py` y `explicacion_alertas_*.md`.

**Municipios.** La Clave_GEO y el nombre salen del catálogo de INEGI, que se vuelve a revisar en cada corrida: si se crea un
municipio, aparece solo. Los calificados están en `nacional.municipios` de `config.yaml`. Para marcar otro como calificado,
agrega ahí su renglón (clave, nombre y estado) y corre con `MODO = "forzar"`. Si una fuente no publica un dato de un municipio
no calificado, la celda queda vacía y se reporta como ALERTA; en uno calificado se reporta como FALLA.

**Municipios nuevos.** Si INEGI agrega un municipio, su renglón en Geografía y Turismo sale en rojo con «Rellenar manualmente»:

1. El script lo anota en `municipios_nuevos.xlsx`, junto a `actualizar.py`. Clave, nombre, estado, región y superficie salen solos.
2. En ese archivo, no en LocalAI, llena tipo y nombre de zona, Franja Fronteriza (Sí o No) y país. Guarda y ciérralo.
3. Corre `actualizar.py`: detecta el cambio, rearma los libros y el rojo se quita. Lo que escribas directamente en LocalAI se pierde,
   porque el libro se arma de nuevo.

Región, metrópoli, capital y frontera se capturaron una sola vez de documentos oficiales y están en `referencia/`, con la URL, la fecha
y el SHA256 de cada uno. La superficie se descarga de INEGI.

## 4. Data México

La API sigue disponible en `https://www.economia.gob.mx/apidatamexico/tesseract`; el dominio anterior
`api.datamexico.org` ya no funciona. No pide token. El módulo `src/localai/datamexico.py` trae funciones listas:
`cubos()`, `consulta(...)` y `contraste_til1()`.

No se usa como insumo, por tres razones:

- Va atrasada: la IED por entidad llega solo a 2024 4T.
- Repite datos de INEGI, Banxico y la SE.
- Su informalidad difiere de la de INEGI en 2010–2021 (hasta 2 pp), porque INEGI reponderó esa parte de la serie.

Sirve como contraste y para explorar. Ejemplo en IDLE:

```python
import sys; sys.path.insert(0, "src")
from localai import datamexico as dm
dm.consulta("fdi_2_state_investment", ["Quarter"], "Investment", State=15).tail()
```

## 5. Si algo falla

- **El sitio no responde** (por ejemplo, DataTur): se reporta y las demás fuentes se revisan igual. Se reintenta en la siguiente corrida.
- **Error de certificado SSL** en la red de la empresa: instala `truststore` (ya viene en `requirements.txt`). El script lo activa solo.
- **Logs de la tarea automática**: están en `output/logs/`.
- **Validación**: el resultado está en `output/VALIDACION_LocalAI.md` y `output/VALIDACION_RegionAI.md`. Antes de entregar no debe haber ninguna FALLA.
- **Falta un año del IMSS**: se cortó esa descarga. Vuelve a correr `actualizar.py`; solo se baja lo que falta.
