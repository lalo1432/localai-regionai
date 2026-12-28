_Explicaciones generales: se insertan en cada corrida. Las cifras vigentes están en la tabla de arriba y en la pestaña Notas._

### Fuentes
1. **IED.** Cifras actualizadas de la Secretaría de Economía. Los flujos vienen acumulados en el año, así que el anual es
   el dato del 4º trimestre.
2. **Informalidad (TIL1).** Se calcula con los microdatos trimestrales de la ENOE, porque INEGI no ofrece descarga directa
   de la serie por entidad. El anual es el promedio de los trimestres; 2020 usa 3 porque la ENOE no se levantó en el 2T.

### ALERTAS
1. **Back-test omitido.** Es normal si no existe `input/valores_base.json` (privado y opcional).
2. **PIBE.** INEGI revisa el año anterior en cada publicación.
3. **Exportaciones.** El Nacional es la suma de las 32 entidades porque la ETEF no publica un total.
4. **IED contra la serie original de la SE.** Los comunicados e informes de la SE usan las cifras con que se anunció cada
   año. El libro usa las actualizadas, que son las comparables entre años.
5. **Precisión de la EIC 2025.** Algunos porcentajes muy pequeños (doctorado) tienen precisión moderada según INEGI
   (coeficiente de variación de 15 a 30 %). Van marcados con color en la pestaña.
6. **Estados con municipios confidenciales en el censo.** INEGI reserva el VACB de unos pocos municipios, así que la suma de
   municipios no llega al total estatal. El total estatal es el publicado y no se ve afectado.
7. **ITAEE y PIBE con crecimientos distintos.** El ITAEE es un indicador trimestral de coyuntura y el PIBE es el cálculo anual.
   La diferencia pasa de un punto en pocos casos, casi todos del año más reciente. Los dos son los publicados.
8. **Municipios nuevos por rellenar.** Se refiere a LocalAI: se llenan en `municipios_nuevos.xlsx`.
