_Explicaciones generales: se insertan en cada corrida. Las cifras vigentes están en la tabla de arriba y en la pestaña Notas._

### FALLA conocida: IMSS pospuesto
Las celdas vacías son la pestaña Empleo Salario (89 municipios × 10 años × 2 columnas). No se estimó nada.

### ALERTAS
1. **Crecimiento real municipal = estatal.** Es consecuencia del método (PIBM = %VACB × PIBE, con %VACB fijo del Censo
   Económico 2024). Se reporta y no se corrige.
2. **Bacalar (23010), remesas vacías.** Banxico no publica serie para Bacalar en CE166. Remesas/PIBM también queda vacío.
3. **Back-test omitido.** Es normal si no existe `input/valores_base.json`, un archivo privado y opcional que no está en
   el repositorio. No afecta los datos de los libros.
4. **Tipo de cambio.** SF60653 (FIX por fecha de liquidación, todos los días). Se cambia con `nacional.tc_serie`.
5. **Turismo.** Un centro DataTur se asigna solo al municipio donde está. Los demás quedan vacíos, no en cero. DataTur
   revisa el año anterior en cada compendio.
6. **Remesas municipales.** Banxico las revisa cada trimestre, así que cambian entre consultas.
7. **Precisión de la EIC 2025.** Es una encuesta por muestra. INEGI califica cada dato por su coeficiente de variación:
   moderada de 15 a 30 %, baja desde 30 %. Son sobre todo porcentajes muy pequeños (doctorado, maestría, hacinamiento) en
   municipios chicos. Los valores son los publicados; en la pestaña van marcados con color.
