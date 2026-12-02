# AE Team – Save to Commercial Info (Fase 1)

Complemento de Outlook con un botón que abre un formulario para guardar el correo seleccionado.
**En la Fase 1 todavía no guarda nada:** muestra el nombre que tendría el archivo y la fila que se agregaría al Excel.

## Archivos
- `manifest.xml`: es lo que se carga en Outlook. Define el botón y dónde están las páginas.
- `taskpane.html`, `taskpane.css`, `taskpane.js`: el panel con el formulario.
- `assets/`: iconos.
- `index.html`: página de inicio (GitHub Pages la necesita).

## 1. Subir los archivos a GitHub Pages
1. Crea una cuenta en github.com, si no tienes.
2. Crea un repositorio **público** llamado `ae-save-email` (New repository).
3. Pulsa **"uploading an existing file"** y arrastra **todo el contenido** de esta carpeta, incluida la carpeta `assets`. Luego pulsa **Commit changes**.
4. Entra a **Settings → Pages**. En "Branch" elige `main` y `/ (root)`, y pulsa **Save**.
5. Espera 1 o 2 minutos. Tu URL será `https://TU-USUARIO.github.io/ae-save-email/`.
   Para comprobar que funciona, abre `https://TU-USUARIO.github.io/ae-save-email/assets/icon-80.png` en el navegador: debe verse el icono.

## 2. Ajustar el manifest
Abre `manifest.xml` con el Bloc de notas y usa **Reemplazar todo**:
`TU-USUARIO` → tu usuario real de GitHub.
Guárdalo. Este manifest editado es el que cargas en Outlook; no hace falta subirlo a GitHub.

## 3. Cargarlo en Outlook
1. En Outlook Web, abre https://aka.ms/olksideload.
2. Ve a **My add-ins → Custom Addins → Add a custom add-in → Add from file…** y elige tu `manifest.xml`.
3. Abre cualquier correo. En la barra de arriba (en Outlook Web, a veces dentro de "…" o de "Apps") aparece **Save to Commercial Info**.
4. En Outlook de escritorio (Windows o Mac) aparece solo, porque va ligado a tu cuenta. Puede tardar un rato; si no sale, reinicia Outlook.

## Cambiar listas o campos
- Modelos de bomba: lista `PUMP_MODELS` al inicio de `taskpane.js`.
- Materiales: lista `MATERIAL_FIELDS`.
Después de editar, sube el archivo de nuevo a GitHub. En 1 o 2 minutos se actualiza para todos (si no se ve el cambio, cierra y abre el panel).

## Qué hace automáticamente
- Detecta el CRM # en el asunto (por ejemplo `CRM-26-1234`, `CRM 26 1234` o `CRM261234`) y lo normaliza a `CRM-26-1234`.
- Si el asunto menciona un modelo (por ejemplo L3HG), lo selecciona solo.
- Pone la fecha de hoy y el nombre del usuario.
- Nombre del archivo: `CRM-26-1234-L3HG-125.eml` (CRM# - Type - Size).
