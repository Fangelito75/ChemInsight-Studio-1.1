ChemInsight Studio Web - versión mejorada
=========================================

Uso:
1. Descomprime el ZIP.
2. Abre index.html en un navegador moderno.
3. Carga un archivo .xlsx, .xls o .csv.
4. Revisa los grupos detectados y pulsa Analizar.

Novedades de esta versión:
- Logo IRNAS-CSIC en la cabecera usando el enlace oficial proporcionado.
- Estadística descriptiva inicial.
- Panel de control de calidad con semáforo Verde/Amarillo/Rojo.
- Detección de muestras potencialmente anómalas mediante distancia PCA, ausentes y ceros.
- Tests exploratorios por variable: ANOVA de una vía, p-value aproximado, FDR Benjamini-Hochberg y η².
- Matriz de confusión Leave-One-Out para PLS-DA.
- VIP interpretado con lectura más intuitiva.
- Exportación Excel ampliada: control de calidad, outliers y tests por variable.
- Informe HTML ampliado.

Notas:
- La app utiliza SheetJS y Plotly desde CDN, por lo que necesita conexión a internet.
- Los resultados PLS-DA/VIP deben interpretarse con prudencia cuando hay pocas muestras o muchas variables.
- Las ecuaciones del modelo se calculan sobre variables preprocesadas, no sobre datos crudos.


Actualización informe con gráficos
- El botón "Descargar informe HTML" ahora captura e incrusta los gráficos generados por Plotly como imágenes PNG dentro del propio HTML.
- Se incluyen PCA, scree plot, heatmap, PLS-DA, matriz de confusión, VIP, outliers, control de calidad y gráficos estadísticos cuando estén disponibles.
- El informe se descarga como ChemInsight_web_report_con_graficos.html.


Actualización de robustez:
- Se corrige el error 'undefined is not an object (evaluating A[0].map)'.
- La app ahora valida matrices vacías o degeneradas antes de PCA/PLS-DA.
- Si Leave-One-Out no es viable por grupos con una sola muestra, usa una predicción de respaldo y lo refleja en la calidad de resultados.
- Los modelos PLS-DA sin componentes estables ya no rompen la app; se muestran VIP=0 y advertencias de interpretación.


Actualización de interfaz:
- Al pulsar Analizar, la página se desplaza suavemente hasta el panel de progreso.
- Se añade el texto: Web desarrollada por el Grupo de Investigación MOSS.


Actualización dendrogramas:
- Añadido dendrograma de muestras sobre matriz procesada.
- Añadido dendrograma de variables principales.
- Exportación de fusiones jerárquicas y orden de hojas en Excel.
- Inclusión de dendrogramas en informe HTML con gráficos.
