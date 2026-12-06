# Costos y Productividad · Lincuna

Aplicación estática para trabajar con documentos PDF desde el navegador, inspirada en la identidad visual de Lincuna.

## Funciones

- Unir varios PDF.
- Dividir un PDF por páginas.
- Extraer el texto de un PDF y crear un archivo DOCX.
- Convertir tablas de PDF a Excel (.xlsx), con OCR para escaneos y una vista previa editable.
- Reordenar las páginas de un PDF mediante arrastrar y soltar.
- Registrar sugerencias de mejora localmente en el navegador.

## Uso local

Abre `index.html` mediante un servidor estático. Por ejemplo, con Node.js instalado:

```powershell
npx serve .
```

> Las librerías se descargan desde CDN al abrir la página. Los PDF se procesan localmente en el navegador. La conversión a Word extrae texto y no pretende preservar el diseño visual original del PDF.

Abre **Más opciones → PDF a Excel** y pulsa **Convertir y descargar**. La aplicación detecta las tablas de las páginas seleccionadas, aplica OCR cuando hace falta y puede repartir el resultado por tabla o por página. El modo automático puede unir tablas que continúan con el mismo encabezado en el mismo PDF. Puedes incluir títulos y notas fuera de las tablas o abrir **Seleccionar y editar una tabla manualmente** para trabajar con una zona.

## Instalación en Windows

La aplicación funciona como una PWA. Al abrirla desde Chrome o Edge a través de HTTPS, aparecerá el botón **Instalar app** en el menú. Selecciónalo para abrir Lincuna PDF desde el menú Inicio como una aplicación independiente.

## Publicación

El proyecto no requiere compilación. Puede activarse con GitHub Pages usando la rama `main` y la raíz (`/`) como origen.
