# Viáticos M&A Capital (versión 3D con Google Sheets)

App web para registrar los gastos de viaje de los colaboradores, con la foto de cada factura.
Cada colaborador ve solo lo suyo; Recursos Humanos (administrador) ve todo, aprueba o rechaza y descarga el reporte.

## Estructura

```
viaticos-mya/
├── index.html              La app (diseño 3D, pantallas y lógica)
├── config.js               La URL de tu Apps Script y la del logo
├── apps-script/
│   └── Code.gs             El servidor: se pega en Apps Script del Google Sheet
└── README.md
```

| Pieza | Dónde vive |
|---|---|
| Página | GitHub Pages |
| Datos | Google Sheet, hojas `usuarios`, `sesiones`, `viajes`, `gastos` |
| Fotos de facturas | Carpeta privada de Google Drive "Viáticos M&A Capital - Facturas" |
| Usuarios y claves | Hoja `usuarios` (la clave se guarda cifrada con sal, nunca en texto) |

Mientras `config.js` esté vacío, la página abre en **modo demostración** con datos de ejemplo.

## Instalación

1. **Abre el Google Sheet** de datos (o crea uno vacío).
2. **Extensiones > Apps Script.** Borra lo que haya y pega todo `apps-script/Code.gs`. Guarda.
3. Arriba elige la función **`configurar`** y pulsa **Ejecutar**. Acepta los permisos.
   Esto crea las cuatro hojas y la carpeta de facturas en tu Drive.
4. **Implementar > Nueva implementación > Aplicación web.**
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier usuario**
5. Copia la URL que termina en `/exec` y pégala en `config.js`.
6. **Sube los archivos a GitHub** y activa GitHub Pages (Settings > Pages > rama `main`).
7. **Crea tu cuenta de inmediato** desde la página: la **primera cuenta que se registra queda como administradora**.
8. Crea a los demás desde la pestaña **Equipo > Nuevo usuario**: nombre, correo, nivel y jefe directo. La app genera una clave temporal; al entrar, cada persona debe cambiarla.

Si luego cambias `Code.gs`: Implementar > Gestionar implementaciones > Editar > Versión nueva.

## Jerarquía de usuarios

| Acción | Colaborador | Supervisor | Administrador |
|---|---|---|---|
| Registrar gastos con foto de factura | Sí | Sí | Sí |
| Ver y crear viajes | Sí | Sí | Sí |
| Ver gastos y facturas | Solo los suyos | Los suyos y los de su equipo | Todos |
| Aprobar o rechazar gastos | No | Los de su equipo (no los propios) | Todos |
| Eliminar un gasto | El suyo, mientras esté pendiente | El suyo, mientras esté pendiente | Cualquiera |
| Editar o eliminar viajes | No | No | Sí |
| Activar cuentas, asignar nivel y jefe directo, poner claves | No | No | Sí |
| Descargar Excel (CSV) | De lo suyo | De su equipo | De todo |

El equipo de un supervisor son las personas que lo tienen como **jefe directo**; se asigna en la pestaña **Equipo**.
El servidor filtra los datos antes de enviarlos: nadie recibe gastos ni fotos fuera de su alcance.

## Seguridad: lo que debes saber

- **No compartas el Google Sheet ni la carpeta de facturas** con los colaboradores. Quien pueda abrir el Sheet ve todo, sin pasar por la app.
- Las claves se guardan con sal y hash, no en texto. Aun así, es un sistema de usuarios hecho a mano: sirve para un equipo pequeño de confianza. Para algo más grande, usa la versión de Supabase.
- No hay "olvidé mi clave" por correo: el administrador pone una clave temporal desde **Equipo**.
- Si el **administrador** olvida su clave: en Apps Script elige la función `recuperarAcceso`, pulsa Ejecutar y lee la clave temporal en "Registro de ejecución".
- Solo la primera cuenta se registra sola; las demás las crea el administrador, así nadie ajeno puede registrarse desde la página pública.
- La sesión dura 30 días por dispositivo.

## Límites de Google Sheets

- Cada acción tarda de 1 a 3 segundos (así responde Apps Script).
- Cómodo hasta unos miles de gastos. Las fotos van a Drive y cuentan contra el espacio de esa cuenta de Google.

## Segunda fase

- Leer la factura con IA para llenar comercio, total e ITBMS.
- Aviso por correo a Recursos Humanos cuando entra un gasto nuevo (Apps Script puede enviarlo con `MailApp`).
- Reporte mensual en PDF por colaborador.
