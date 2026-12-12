# Inkora para Word, Excel y Outlook

Complemento de Office que añade el botón **Enviar a Inkora** en Word, Excel y Outlook (Microsoft 365).
Sube el documento (o el adjunto) a tu OneDrive, a `Inkora/Bandeja`, y abre Inkora para firmarlo o rellenarlo.

- **Word:** se envía ya convertido a PDF.
- **Excel:** se envía el libro; Microsoft lo convierte a PDF cuando Inkora lo abre.
- **Outlook:** eliges uno de los adjuntos PDF, Word o Excel del correo.

No contiene secretos. `config.js` solo lleva el *Id. de aplicación* de Azure, que es público.
Se publica tal cual en GitHub Pages: `https://misaelgarcia.github.io/inkora-office/`.

## Instalar (carga lateral, sin tienda)

**Word y Excel (Microsoft 365, escritorio o web)**
1. Descarga `manifest-word-excel.xml`.
2. En Word: **Inicio > Complementos > Más complementos > Mis complementos > Cargar mi complemento**.
3. Elige el archivo y pulsa **Cargar**. Aparece el botón **Enviar a Inkora** en la pestaña Inicio.
4. Repite en Excel (el mismo archivo sirve para los dos).

**Outlook (nuevo Outlook, Outlook en la web u Outlook.com)**
1. Abre `https://aka.ms/olksideload` con tu cuenta. Se abre **Complementos para Outlook**.
2. Ve a **Mis complementos > Complementos personalizados > Agregar un complemento personalizado > Agregar desde archivo**.
3. Elige `manifest-outlook.xml`. Al abrir un correo con adjuntos verás **Enviar a Inkora**.

## Requisitos en Azure

En la app **Inkora** de *Registros de aplicaciones*:
- **Autenticación > Agregar una plataforma > Aplicación de página única** con estas dos URI:
  - `https://misaelgarcia.github.io/inkora-office/taskpane.html`
  - `brk-multihub://misaelgarcia.github.io`
- Permiso delegado de Microsoft Graph `Files.ReadWrite` (ya lo pide Inkora).

## Archivos

| Archivo | Para qué sirve |
| --- | --- |
| `taskpane.html`, `taskpane.js`, `taskpane.css` | El panel lateral |
| `config.js` | Id. de aplicación y carpeta de la Bandeja |
| `commands.html` | Página vacía que Office exige para los botones |
| `manifest-word-excel.xml`, `manifest-outlook.xml` | Lo que cargas en Office |
| `vendor/msal-browser-4.30.0.min.js` | Biblioteca oficial de Microsoft para iniciar sesión (MSAL) |
