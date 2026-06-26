# OCR DxN

Aplicacion de escritorio para convertir PDFs o imagenes a texto estructurado y, si hace falta, extraer tablas a CSV, Excel o Word.

## Instalacion

```powershell
python -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
```

## Interfaz grafica

```powershell
.\.venv\Scripts\python app.py
```

Selecciona el PDF o imagen, la carpeta de salida, el tipo `documento_ocr`, el formato final (`docx` o `txt`), el rango de paginas y presiona **Iniciar**.

En Word puedes elegir:

- `Solo texto`: crea un documento limpio con el texto detectado.
- `Pagina con estructura`: intenta reconstruir encabezado, pie de pagina, logos, imagenes y contenido por regiones usando coordenadas.

## Modo consola

```powershell
.\.venv\Scripts\python cli.py --pdf C:\ruta\archivo.pdf --salida salida\documento_convertido.docx
```

Para generar Word conservando estructura visual:

```powershell
.\.venv\Scripts\python cli.py --pdf C:\ruta\archivo.pdf --salida salida\documento_estructura.docx --diseno-word structured
```

Para generar texto plano:

```powershell
.\.venv\Scripts\python cli.py --pdf C:\ruta\archivo.pdf --salida salida\documento_convertido.txt
```

Tipos de extraccion:

- `documento_ocr`: convierte el documento completo conservando orden visual, encabezados, pies, imagenes detectadas, tablas detectadas y coordenadas aproximadas. Ignora candidatos de marca de agua o fondo.
- `columnas_objetivo`: busca columnas como departamento, municipio, puesto, direccion, mujeres, hombres, total y mesas domingo.
- `todas`: exporta todas las tablas encontradas.
