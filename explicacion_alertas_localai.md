_Explicaciones generales: se insertan en cada corrida. Las cifras vigentes están en la tabla de arriba y en la pestaña Notas._

### ALERTAS
1. **Crecimiento real municipal = estatal.** Es consecuencia del método (PIBM = %VACB × PIBE, con %VACB fijo del Censo
   Económico 2024). Se reporta y no se corrige.
2. **Remesas vacías.** Banxico no publica serie en CE166 para Bacalar (calificado) ni para otros municipios de creación
   reciente. Remesas/PIBM también queda vacío.
3. **Back-test omitido.** Es normal si no existe `input/valores_base.json`, un archivo privado y opcional que no está en
   el repositorio. No afecta los datos de los libros.
4. **Tipo de cambio.** SF60653 (FIX por fecha de liquidación, todos los días). Se cambia con `nacional.tc_serie`.
5. **Turismo.** Un centro DataTur se asigna solo al municipio donde está. Los demás quedan vacíos, no en cero. DataTur
   revisa el año anterior en cada compendio.
6. **Remesas municipales.** Banxico las revisa cada trimestre, así que cambian entre consultas.
7. **Precisión de la EIC 2025.** Es una encuesta por muestra. INEGI califica cada dato por su coeficiente de variación:
   moderada de 15 a 30 %, baja desde 30 %. Son sobre todo porcentajes muy pequeños (doctorado, maestría, hacinamiento) en
   municipios chicos. Los valores son los publicados; en la pestaña van marcados con color.
8. **Municipios no calificados sin dato.** Son sobre todo los de creación reciente, que varias fuentes todavía no publican
   por separado, y los pocos cuyo VACB reserva INEGI. Quedan vacíos; el check Cobertura dice cuáles son en cada fuente.
9. **Nombres distintos entre INEGI y CONAPO.** La clave es la misma; el nombre cambió después de 2020. El libro usa el
   vigente de INEGI. Los calificados conservan el nombre de la base.
10. **PIBM negativo.** En unos pocos municipios no calificados INEGI publica un VACB negativo en el censo. El PIBM y sus
   derivados salen negativos por el método. Se reporta y no se corrige.
11. **Municipios con muestra insuficiente.** INEGI no calculó su Rezago Social y en los tabulados de la EIC los rellena con
   ceros. Esos ceros no son datos: las celdas quedan vacías.
12. **Rangos en municipios no calificados.** Hay municipios muy pequeños donde una planta, una mina o las remesas pesan más
   que el resto de la economía. El valor es el que resulta de los datos publicados.
13. **Empleo Salario, Ciudad de México.** Los datos abiertos del IMSS traen a la Ciudad de México sin alcaldía. Sus 16
   demarcaciones quedan vacías; el total del IMSS sí las incluye.
14. **Empleo Salario, municipios sin puestos.** El archivo del IMSS no trae renglones de esos municipios en ese año. La celda
   queda vacía, no en cero. En Oaxaca hay dos municipios llamados San Juan Mixtepec y el IMSS no dice cuál es cada clave: quedan
   vacíos los dos. Eldorado y Juan José Ríos (Sinaloa) son nuevos y todavía no tienen clave del IMSS.
15. **Empleo Salario, cambios grandes.** Son los datos publicados. El IMSS cuenta los puestos en el municipio donde ubica
   al patrón (Glosario de sus mapas interactivos), así que el alta o la mudanza de una empresa grande mueve el total.
16. **Archivo del IMSS con el final repetido.** El de diciembre de 2022 trae dos veces sus últimos 890 renglones (25,367 puestos).
   Sin la repetición da 21,372,896 puestos, la cifra del comunicado 009/2023 del IMSS. Eran de la Ciudad de México: ningún
   municipio cambia. El archivo crudo se guarda sin tocar.
17. **Municipios nuevos por rellenar.** Aparecen en rojo en Geografía y Turismo cuando INEGI agrega un municipio. Se llenan en
   `municipios_nuevos.xlsx` y se quitan solos en la siguiente corrida.
