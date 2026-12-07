# Balance

App personal de finanzas para equilibrar los ejes de la vida: hogar, deudas, transporte, proyectos, vida social y ahorro.

- **Figura ideal vs. real**, ejes configurables, imprevistos que reacomodan el plan y metas con caminos.
- **Asistente** por texto o dictado: anota, responde “¿cómo voy?”, “¿me da para…?”, y aprende palabras nuevas.
- **Varios usuarios con datos cifrados**: cada persona tiene su hoja y su contraseña; quien administra no puede leer los datos. Código de recuperación para quien olvide la contraseña.
- **Siri**: un atajo envía lo dictado a la bandeja del usuario y la app lo anota al abrirse.

## Administración
El servidor está en `apps-script/Code.gs` (Google Apps Script). En la hoja de administración, el menú **Balance → Nuevo usuario** crea la hoja de la persona y su link de conexión.
