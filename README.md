# Google Forms a Moodle (GIFT) por lotes
[![DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.25662371.svg)](https://doi.org/10.5281/zenodo.25662371)****

Hoja de control en Google Sheets para exportar **varios formularios de Google Forms a la vez** a formato GIFT (Moodle) o a una hoja de cálculo. Lista tus formularios, marca los que quieras y exporta.

Es la versión **por lotes** del proyecto [google-forms-a-moodle-gift](https://github.com/jmesa65/google-forms-a-moodle-gift), pensada para quien necesita convertir muchos cuestionarios. Aquella versión previa sigue disponible y es la adecuada para conversiones individuales o para pocos cuestionarios.

Autor: [Joaquín Mesa](https://educaptic.wordpress.com/) · Licencia: [AGPL v3](LICENSE)

## ¿Qué script necesito?

| Necesito... | Usa |
|---|---|
| Convertir un formulario desde el propio Google Forms, con menú | [Versión previa](https://github.com/jmesa65/google-forms-a-moodle-gift) |
| Convertir unos pocos formularios indicando su ID | [Versión previa](https://github.com/jmesa65/google-forms-a-moodle-gift) |
| **Elegir de una lista y convertir muchos formularios de una vez, con una hoja de control** | **Este repositorio** |

## Instalación

1. Crea una hoja de cálculo nueva en Google Sheets.
2. Ve a **Extensiones → Apps Script**, borra el contenido, pega el contenido de [`Code.gs`](Code.gs) y guarda.

![Captura con el menú "Extensiones" de la hoja de cálculo y la opción "Apps Script" marcada.](docs/hoja%20de%20c%C3%A1lculo_men%C3%BA_extensiones.jpg)

![Captura de Apps Script, con el lugar donde copiar el código y con el botón de "Guardar" marcado.](docs/hoja%20de%20c%C3%A1lculo_apps_script.jpg)

3. Recarga la hoja de cálculo. Aparecerá el menú **Formularios a Moodle**.

![Captura del nuevo menú "Formularios a Moodle".](docs/hoja%20de%20c%C3%A1lculo_men%C3%BA_formularios%20a%20Moodle.jpg)

4. La primera vez, Google pedirá autorización (Formularios, Drive y Hojas de cálculo).

## Uso

1. **Formularios a Moodle → Listar mis formularios.** Se rellena la hoja *Formularios* con todos tus formularios de Drive, los más recientes primero.

![Captura de una generación de "Listar mis formularios" en proceso del script.](docs/hoja%20de%20c%C3%A1lculo_men%C3%BA_listar%20formularios%20a%20Moodle.jpg)

![Captura de una generación de "Listar mis formularios" una vez ejecutado el script.](docs/hoja%20de%20c%C3%A1lculo_men%C3%BA_listar%20formularios%20a%20Moodle2.jpg)

2. Marca la casilla **Exportar** de los que quieras. Puedes filtrar por nombre con el filtro de la hoja y usar **Marcar todos los visibles**. Elige **Exportar marcados a GIFT (Moodle)** o **Exportar marcados a Hoja de cálculo**. Los archivos se guardan en la carpeta *Exportaciones Forms a Moodle* de tu Drive (o en otra que elijas con **Elegir carpeta de resultados**). Si la ejecución se interrumpe por tiempo, los formularios sin procesar siguen marcados: vuelve a ejecutar la exportación para continuar.

![Captura de "Exportar..." y sus opciones, así como la opción de "Elegir carpeta de resultados".](docs/hoja%20de%20c%C3%A1lculo_casilla%20exportar.jpg)

3. Las columnas *Estado* y *Resultado* indican el resultado de cada formulario, con enlace al archivo.

![Captura de las columnas "Estado" y "Resultado".](docs/hoja%20de%20c%C3%A1lculo_exportar_resultados2.jpg)

## Qué se exporta

- Opción múltiple, lista desplegable y casillas de verificación, con una o varias respuestas correctas.
- Los elementos que requieren intervención manual se marcan en el GIFT con comentarios `// REVISAR`.
- Para leer las respuestas correctas, el formulario debe estar configurado como **cuestionario**.

## Limitaciones

- Apps Script no permite leer las respuestas correctas de las cuadrículas ni de las preguntas de respuesta corta. Los párrafos se exportan como ensayo.
- Las ejecuciones de Apps Script tienen un límite de tiempo (6 minutos en cuentas habituales). El script se detiene a los 5 y permite continuar.
- La lógica de conversión es la misma que la del repositorio [google-forms-a-moodle-gift](https://github.com/jmesa65/google-forms-a-moodle-gift), pero está duplicada para que este script funcione pegando un solo archivo.

## Licencia

GNU Affero General Public License v3 (AGPL v3).
