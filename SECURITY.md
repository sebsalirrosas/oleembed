# Política de seguridad

## Reportar una vulnerabilidad

Por favor **no abras un issue público** para vulnerabilidades. Repórtalas de
forma privada desde la pestaña **Security → Report a vulnerability** de este
repositorio en GitHub (GitHub Private Vulnerability Reporting).

Incluye, si puedes: versión de `oleembed`, versión de Python/Windows, pasos
para reproducir y un archivo de ejemplo mínimo.

## Alcance

`oleembed` genera `.docx` a partir de una plantilla y una lista de archivos
que le pasa el llamador. Ver la sección **Seguridad** del `README.md` para
las suposiciones de confianza (plantillas propias, filtrado de extensiones
de anexos de terceros).
