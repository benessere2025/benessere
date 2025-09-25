
# Açaí Financial Model – Streamlit Web App

Esta app publica tu Excel financiero en la web con **las mismas pestañas** como **menú**.
Permite **editar** y **recalcular** métricas clave (UnitEconomics y Forecast12M) a partir de la hoja **Assumptions**.

## Estructura esperada del Excel
- **Assumptions**: dos columnas (Campo, Valor). Ej.: *Price per bowl*, *Açaí cost per bowl*, *Working days per month*, *Starting units per day (Month 1)*, *Monthly growth rate*, etc.
- **UnitEconomics**: se puede recalcular desde *Assumptions*.
- **Forecast12M**: se puede recalcular desde *Assumptions* y *UnitEconomics*.
- **UseOfFunds**: libre/tabla.

> Si alguna hoja no existe, la app seguirá funcionando y podrás crearla/editarla.

## Cómo ejecutar
1. Instala dependencias:
   ```bash
   pip install -r requirements.txt
   ```
2. Coloca tu Excel en la misma carpeta con el nombre `Financial_Model_Acai_Lite.xlsx`
   (o súbelo desde la interfaz web).
3. Ejecuta:
   ```bash
   streamlit run app.py
   ```
4. Abre el enlace local que te muestra Streamlit.

## Notas
- El botón **Recalcular** genera **UnitEconomics** y **Forecast12M** desde los valores de **Assumptions**.
- El botón **Guardar como nuevo Excel** exporta todas las hojas (incluyendo tus ediciones) a un nuevo archivo.
