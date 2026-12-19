# Xiomarita Analytics PRO 2.2

## Reportes y consistencia
- Corregida la sintaxis de fórmulas del exportador Excel (`cell.f` sin el prefijo `=`).
- Añadido control de calidad para métodos de pago históricos no registrados y costos históricos ausentes.
- PDF y Excel documentan el uso de costo actual referencial cuando una línea antigua no guardó costo.
- Se conserva el costo unitario en las líneas de venta nuevas.

## Seguridad y respaldos
- Copias automáticas diarias del archivo SQLite antes de su primera modificación del día.
- Rotación automática para conservar hasta 30 respaldos recientes.
- Endpoint autenticado para crear una copia SQLite manual y consultar su estado.
- Descarga de respaldo JSON con metadatos y fecha.
- Restauración de respaldo JSON con validación, confirmación y sincronización con SQLite.
- Validación de las colecciones principales al guardar la base central.

## Conservación de datos
- La actualización no contiene la carpeta `data` ni reemplaza fotografías del usuario.
- Mantener una copia de seguridad externa antes de actualizar.
