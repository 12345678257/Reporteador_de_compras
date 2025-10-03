# 🛒 Dashboard de Compras — Reporteador (Streamlit)

Este proyecto contiene un **dashboard de compras** con filtros, KPIs y gráficos con etiquetas, además de exportación a Excel/ZIP.

## Requisitos
```bash
pip install -r requirements.txt
```

## Ejecutar en local
```bash
streamlit run app_dashboard_compras.py
```

## Estructura
- `app_dashboard_compras.py` — app principal de Streamlit.
- `requirements.txt` — dependencias mínimas.
- `README.md` — instrucciones.

## Notas
- Puedes colocar tu Excel en la misma carpeta con el nombre `Informes de compras semestre_19-06-2025.xlsx` o subirlo desde la barra lateral de la app.
- La app autodetecta columnas típicas: **FECHA/FECHA_YYYYMMDD**, **TOTAL**, **VALOR_UNITARIO**, **CANTIDAD**, **PROVEEDOR**, **DESCRIPCION_ARTICULO**, **SEDE**, **CLASE**, **CENTRO_COSTO**, **ESTADO_OC**, **ORDEN_DE_COMPRA**, **BODEGA**, **SUBTOTAL**, **IMPUESTOS**.
- Incluye filtros por **OC**, **Bodega**, rangos numéricos (Cantidad, Unitario, Subtotal, Impuestos, Total), variación **Mes a Mes (MoM)** y **% participación**.
- Pestañas: **Compras por mes**, **Proveedores**, **Artículos**, **Bodegas**, **Desglose Sede→Proveedor→Artículo**, **Traza/Datos**.

¡Listo para subir a GitHub!
