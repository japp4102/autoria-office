# Autoría en documentos de Office y PDF

[English](README.en.md)

Los documentos que genera un programa suelen quedar con autor "python-docx", "openpyxl" o vacío. Esta herramienta pone el nombre correcto en Word, Excel, PowerPoint y PDF, y no toca los que ya tienen autor.

## Uso

```
python poner_autoria.py --autor "Ana Ruiz" --simular carpeta
python poner_autoria.py --autor "Ana Ruiz" carpeta
```

`--generico "usuario1"` agrega otro valor que se puede reemplazar. `--excluir` salta rutas y `--registro cambios.csv` guarda el detalle.

## Cómo protege los archivos

- Copia el original a una carpeta de respaldo antes de escribir.
- Trabaja sobre un archivo temporal, valida el XML y solo entonces reemplaza.
- Conserva la fecha de modificación y el nombre de quien lo haya editado después.
- Vuelve a leer el autor al final. Si no quedó como se pidió, lo informa como error.

La validación existe por una razón concreta: openpyxl declara el espacio de nombres `dc` dentro de la propia etiqueta `<dc:creator>`. Si se reemplaza la etiqueta sin conservarlo, Excel pide reparar el archivo. Hay una prueba para ese caso.

## Requisitos

Python 3.10 o superior. Para PDF hace falta `pip install pypdf`. Los PDF cifrados y los archivos de Office sin `docProps/core.xml` se informan como error y no se cambian.

```
python -m unittest discover -s tests
```

Úsala con documentos propios: cambia los metadatos, no quién escribió el contenido.

Autor: John Alejandro Pérez Pérez. Licencia MIT.
