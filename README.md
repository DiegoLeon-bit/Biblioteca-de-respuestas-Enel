# Biblioteca de respuestas Enel para Word en la web — v1.0.0

## Complemento totalmente independiente

Este proyecto es un complemento nuevo y separado del complemento de etiquetas / Asistente Enel que ya existe. Tiene su propio identificador de Office, manifiesto XML, página, JavaScript, estilos, biblioteca y clave de almacenamiento. **No reemplaza, modifica ni necesita ninguno de los archivos del otro complemento.** Los dos pueden estar instalados al mismo tiempo en Word para la web.

## Funciones

- **Cargar párrafos del documento:** lee los párrafos del documento de Word que esté abierto, incluidos los que se encuentren en tablas (requiere WordApi 1.3).
- **Títulos editables:** cada párrafo aparece con un título inicial sugerido que puedes cambiar.
- **Copiar bloque:** copia el texto completo para pegarlo en una respuesta, Salesforce u otra aplicación.
- **Ir al párrafo:** busca y selecciona en Word el párrafo del que salió el bloque, mientras esté abierto el documento fuente.
- **Guardar selección de Word:** selecciona un párrafo o fragmento en Word y conviértelo en una plantilla.
- **Crear plantilla:** guarda un bloque manualmente, sin necesitar un documento fuente.
- **Buscar:** busca palabras tanto en los títulos como en el contenido.
- **Editar y eliminar:** administra los bloques que hayas guardado.
- **Exportar e importar:** respalda o traslada la biblioteca con un archivo JSON.

## Publicación independiente en GitHub Pages

El manifiesto de este paquete apunta a un repositorio nuevo llamado `biblioteca-respuestas-enel`, separado del repositorio de tu complemento actual.

1. En GitHub, crea un repositorio nuevo llamado **`biblioteca-respuestas-enel`**. No uses el repositorio `asistente-word-enel` para reemplazar archivos.
2. Descomprime este ZIP y carga el contenido de la carpeta `biblioteca-respuestas-enel` directamente en la raíz del repositorio nuevo. Deben quedar `index.html`, `taskpane.js`, `taskpane.css`, `manifest-biblioteca-respuestas.xml`, `README.md` y la carpeta `assets` en ese nivel.
3. En el repositorio nuevo, entra a **Settings > Pages** y activa GitHub Pages para la rama `main`, carpeta `/ (root)`.
4. Espera a que GitHub Pages publique el sitio y comprueba que abra esta dirección: `https://diegoleon-bit.github.io/biblioteca-respuestas-enel/`.
5. Abre `manifest-biblioteca-respuestas.xml` y confirma que `SourceLocation`, `IconUrl` y `HighResolutionIconUrl` coincidan con la dirección pública de GitHub Pages. El manifiesto de este paquete ya está configurado para el repositorio independiente indicado arriba.

Si eliges otro nombre de repositorio o cuenta de GitHub, actualiza esas tres URL en el manifiesto antes de instalarlo.

## Instalar en Word para la web

1. Abre Word desde Microsoft 365 en el navegador y abre un documento.
2. En Word, selecciona **Inicio > Complementos > Más complementos** (la ruta puede variar ligeramente según la interfaz de tu cuenta).
3. En la ventana de complementos, abre **Mis complementos** o **Administrar mis complementos** y elige **Cargar mi complemento** (*Upload My Add-in*).
4. Selecciona el archivo `manifest-biblioteca-respuestas.xml` de este paquete y cárgalo.
5. Busca **Biblioteca de respuestas Enel** entre tus complementos y abre el panel.

La carga manual del manifiesto puede estar restringida por las políticas de la organización de Microsoft 365. Si no aparece la opción para cargarlo, puede ser necesario que el administrador habilite complementos personalizados o lo distribuya desde el centro de administración.

## Cómo utilizarlo

1. Abre el documento Word que contiene tus respuestas o plantillas.
2. Abre el panel **Biblioteca de respuestas Enel**.
3. Pulsa **Cargar párrafos del documento**.
4. Cambia el título de los párrafos que quieras identificar y pulsa **Guardar en biblioteca** en cada bloque que quieras conservar.
5. Para reutilizar uno, búscalo por título o por cualquier palabra del texto y pulsa **Copiar bloque**.
6. Para regresar al párrafo de origen, pulsa **Ir al párrafo**. Debes tener abierto el documento donde se guardó ese bloque.

También puedes seleccionar un fragmento directamente en Word y pulsar **Guardar selección de Word**, o crear una plantilla manual desde **Crear plantilla**.

## Almacenamiento y privacidad

La biblioteca se guarda en el almacenamiento local del navegador/perfil que utiliza el panel. Por ello, los bloques persisten al volver a abrirlo en ese mismo perfil, pero no se sincronizan automáticamente con otros equipos, perfiles o navegadores. Usa **Exportar biblioteca** e **Importar biblioteca** para respaldarlos o trasladarlos.

El código no envía los párrafos ni los bloques a un servidor propio. Word proporciona el texto al complemento cuando pulsas los botones de lectura o captura. El manifiesto solicita `ReadDocument`: el complemento lee texto y selecciona párrafos, pero no modifica el documento.

## Compatibilidad y límites

- Diseñado para **Word para la web (Microsoft 365)** y servido por HTTPS mediante GitHub Pages.
- Utiliza el CDN oficial de Office.js y Word JavaScript API (`Word.run`, `document.body.paragraphs`, `document.getSelection()` y `Paragraph.select()`).
- Requiere `WordApi 1.3` para incluir también párrafos ubicados dentro de tablas. La documentación de Microsoft indica que las colecciones de párrafos incluyen párrafos de tablas desde WordApi 1.3.
- El contenido se copia como texto plano; no se preservan estilos, imágenes ni tablas al copiar un bloque.
- Los párrafos de encabezados y pies de página no se cargan; el botón lee el cuerpo principal del documento.
- La biblioteca usa una clave de almacenamiento propia y no comparte datos con otros complementos.

No requiere Node.js, npm ni un servidor backend. Sí requiere que el panel y los iconos estén publicados en una dirección HTTPS accesible.
