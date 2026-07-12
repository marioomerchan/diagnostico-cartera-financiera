# Dashboard Streamlit elegante — Financiera Andina

## Archivos

- `app_cartera.py`: aplicación principal.
- `requirements.txt`: dependencias.
- `.streamlit/config.toml`: tema visual.

## Diseño

La aplicación utiliza una sola paleta azul–grafito:

- azul marino para encabezados;
- azul petróleo para acentos;
- grises azulados para fondos y bordes;
- escala secuencial azul para gráficos.

## Fuente de datos

La app busca:

```text
C:\Users\mmerchan\Desktop\MODELO CARTERA\Base_Cartera_Simulada.xlsx
```

También permite cargar el archivo desde la barra lateral.

## Instalación

```bash
cd "C:\Users\mmerchan\Desktop\MODELO CARTERA"
python -m pip install -r requirements.txt
```

## Ejecución

```bash
streamlit run app_cartera_elegante.py
```