_Escrito el 2026-12-07 y resumido para el repositorio. `run_nacional.py` inserta este archivo en cada corrida._

### Fuentes
1. **IED.** Cifras actualizadas de la Secretaría de Economía. Los flujos vienen acumulados en el año, así que el anual es
   el dato del 4º trimestre.
2. **Informalidad (TIL1).** Indicadores estratégicos de la ENOE (Infolaboral), exportado a XLSX con el navegador porque el
   tabulado no tiene descarga directa; viene incluido en `data/raw/inegi/`. El anual es el promedio de los trimestres;
   2020 usa 3 porque la ENOE no se levantó en el 2T.

### ALERTAS
1. **Back-test omitido.** Es normal si no existe `input/valores_base.json` (privado y opcional).
2. **PIBE 2024.** INEGI lo revisó (columna '2024R') al publicar el PIBE 2025 preliminar.
3. **Exportaciones.** El Nacional es la suma de las 32 entidades porque la ETEF no publica un total.
4. **Remesas 2024 y 2025 contra el comunicado de Banxico.** El de diciembre de 2025 dice 64,746 y 61,791. Banxico revisó
   la serie después; la vigente (SE27803) es la que usa el libro. Los comunicados están en `data/raw/banxico/`.
5. **IED contra el informe de la SE de 4T 2025.** El informe usa cifras originalmente publicadas (Nacional 40,871; Edomex
   3,279 en 2025 y 2,642 en 2024). El libro usa las actualizadas, que son las comparables entre años.
6. **Precisión de la EIC 2025.** Tres porcentajes de doctorado tienen precisión moderada (coeficiente de variación de 15 a
   30 %). Van marcados con color en la pestaña.
