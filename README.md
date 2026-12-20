# 🍫 Cacao T/C — Análisis de Teobromina y Cafeína en Cacao

Aplicación interactiva desarrollada en **Streamlit** para visualizar, mapear y analizar concentraciones de **teobromina (T)**, **cafeína (C)** y la **relación T/C** en muestras de cacao venezolano.

## ✨ Funcionalidades

- **Resumen estadístico**: KPIs globales, gráficos de barras con desviación estándar (± DE), dispersión T vs C y tabla resumen exportable a CSV/Excel.
- **Mapa geográfico interactivo (Folium)**: Ubicación de muestras con colores por origen, capas seleccionables (OpenStreetMap, CartoDB Positron, Satélite Esri) y popups detallados.
- **Ficha de muestras**: Galería fotográfica por muestra, descripción morfológica de cáscaras y semillas, perfil orientativo T/C y réplicas individuales.
- **Comparador lado a lado**: Comparación visual y numérica de 2 a 6 muestras simultáneamente.
- **Análisis y exportación**: Filtros combinados por origen, muestra y rango T/C, trazabilidad de valores extremos excluidos y descarga en CSV/Excel.
- **Quimiometría T/C**: Correlación de Pearson ($r$, $R^2$), líneas iso-T/C, bandas referenciales (Criollo / Trinitario / Forastero) y distribución por origen.

## 🚀 Ejecución local

```bash
pip install -r requirements.txt
streamlit run app.py
```

## 📁 Estructura

```text
cacao_tc/
├── app.py                 # Aplicación principal Streamlit
├── data/data.xlsx         # Dataset optimizado de muestras y análisis
├── imagenes/              # Fotografías de muestras por código
├── .streamlit/config.toml # Tema visual
└── requirements.txt       # Dependencias Python
```
