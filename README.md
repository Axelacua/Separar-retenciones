# Separador de Retenciones — UP Tesorería

App web para separar el PDF masivo de retenciones en PDFs individuales por factura.

## Cómo usar
1. Subir el PDF con todas las retenciones
2. Subir el Excel con columnas: Nombre | Factura | Código UDP
3. Descargar el ZIP con los PDFs separados

## Deploy en Railway
1. Crear cuenta en railway.app
2. New Project → Deploy from GitHub
3. Seleccionar este repositorio
4. Railway detecta automáticamente el Procfile y despliega

## Estructura del Excel esperada
| NOMBRE | FACTURA | OBSERVACIONES |
|--------|---------|---------------|
| PROVEEDOR SA | 0002-00000041 | UDP30715259970C00184799 |
