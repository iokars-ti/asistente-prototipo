# Prototipo de una pantalla: Urgentes desde SharePoint

Solo lectura. Inicio de sesión con Microsoft (MSAL.js 4.30.0, vendorizado) + lista **Urgentes** del sitio del asistente por Microsoft Graph.
Sin servidor: la PC del piloto no se toca. `?demo=1` muestra datos ficticios sin iniciar sesión.

`config.js` ya trae clientId f8a62ddf-…, tenantId y sitioId. Redirección: `https://iokars-ti.github.io/asistente-prototipo/`.
Permiso: delegado `Sites.Selected` (Graph) + acceso del registro al sitio (script `otorgar-sites-selected.ps1`, rol Write; el efectivo lo limita lo que el ingeniero tiene en cada lista).
Hash SHA-384 de vendor/msal-browser.min.js: RGxxfG5yRS8DLU7ZJ8OoLhbV/BsJFHyPuMVHrTLbpj3t5Z15LnviJmaznKY/a7LZ (npm @azure/msal-browser@4.30.0).
