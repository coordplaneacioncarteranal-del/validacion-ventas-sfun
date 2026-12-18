# Validación de ventas pendientes · Jardines del Renacer

Tablero que valida todos los **Contratos iniciales en "Pendiente de validación"** de SFUN contra:

1. **La biblia de productos activos** (`biblia_productos.xlsx`): productos, excedentes por edad, parentescos, especies y servicios adicionales.
2. **Los parámetros del Plan en SFUN**: edad del titular, afiliados mínimos y totales, canales con cuota inicial, municipios y seguro de vida.
3. **La firma del cliente**: OTP digital, trazo digital, contrato físico adjunto o sin firma.

Cada contrato queda en **CUMPLE** o **NO CUMPLE**. Si no cumple, se muestra la política incumplida, el motivo y el detalle, con el link al contrato en SFUN y a sus adjuntos.

## Políticas de rechazo

| Política | Qué valida |
|---|---|
| Firma del cliente | Firma digital OTP o trazo, contrato firmado adjunto o soporte de firma física |
| Producto | Producto activo en la biblia, habilitado en SFUN y tipo de contrato permitido |
| Excedentes / Edad | Edad de cada beneficiario dentro de los rangos de la biblia y edad del titular |
| Parentescos | Parentesco permitido para el producto, cantidad y edad por parentesco |
| Especies / Mascotas | Especie permitida, edad máxima y cantidad de mascotas |
| Servicios adicionales | Servicios obligatorios (automáticos), no permitidos, duplicados y valor según la biblia |
| Liquidación (precio) | En venta nueva: excedentes, servicios y mascotas cobrados vs la biblia |
| Parámetros SFUN | Canal, cuota inicial exigida, afiliados mínimos y totales, municipio, titular y cédula |

## Uso

- Tablero: `docs/index.html` (también publicado en GitHub Pages desde la carpeta `/docs`).
- Actualizar: ejecutar `actualizar.bat`, que valida y publica en GitHub si el repositorio está configurado.
- `config.json` (credenciales de SFUN) y la biblia **no** se suben al repositorio.
