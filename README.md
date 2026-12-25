# Carritos

PWA para registrar la salida y devolución de carritos de publicaciones, con avisos a responsables y registro en Google Sheets mediante Google Apps Script.

## Archivos principales

- `index.html`: interfaz principal de la PWA.
- `apps-script.gs`: código de Google Apps Script para registrar avisos/reportes en Google Sheets y enviar alertas.
- `manifest.webmanifest`: configuración PWA para pantalla de inicio.
- `icon-192.png`, `icon-512.png`, `apple-touch-icon.png`: iconos de la app.

## Funciones conocidas

- Registro de carritos fuera y devueltos.
- Estado por fila: Fuera / Devuelto / Más de 24 h.
- Alerta cuando un carrito pasa más de 24 horas fuera.
- Recordatorio a la persona responsable si no devuelve en 24 horas.
- Campo opcional de teléfono o correo al recoger.
- Con correo, se envía recordatorio; con teléfono, la alerta incluye enlace de WhatsApp.
- Envío de avisos y reportes a Google Sheets con un botón; WhatsApp queda como respaldo si el envío falla.

## Privacidad y seguridad

- Este repositorio es público. No guardar teléfonos, correos, nombres sensibles, claves, tokens ni datos privados en el código.
- Revisar permisos del Apps Script y de la hoja de Google antes de compartir enlaces.
- Validar que el endpoint de Apps Script no acepte envíos no autorizados o datos manipulados.
- Si se manejan datos sensibles de responsables, considerar mover el repositorio a privado.

## Despliegue / prueba sugerida

1. Publicar `index.html` y archivos PWA en el hosting usado.
2. Crear o actualizar el proyecto de Google Apps Script con `apps-script.gs`.
3. Configurar la hoja de Google destino y permisos mínimos necesarios.
4. Probar registro, devolución, alerta de 24 horas, correo y enlace de WhatsApp con datos de prueba.
5. Verificar en iPhone/Safari y Android/Chrome que la PWA se instala y se ve bien.

## Próximos pasos sugeridos

- Documentar URL pública y URL del Apps Script sin exponer secretos.
- Añadir pruebas manuales de aceptación.
- Revisar validación de nombre/apellido, teléfono y correo.
- Definir quién recibe alertas y cada cuánto se revisan carritos atrasados.
