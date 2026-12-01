# Certificados de esterilización

Piloto web local de Sterinova. En Windows, abre **Iniciar_Web.bat** y entra en
[Certificados](http://127.0.0.1:3002). Se requiere Python y, para emitir PDF,
Chrome o Edge. El iniciador crea su propio entorno e instala las dependencias.

La aplicación crea su base de datos y archivos de prueba dentro de
`piloto_web/` al usarse. El correo está desactivado. Los respaldos de prueba
se pueden restaurar en la misma instalación.

Para probar desde esta carpeta después de instalar las dependencias, ejecuta
`./.venv/Scripts/python.exe -m unittest discover -s tests -v`.

## Vista previa privada en Vercel con TiDB Cloud Starter

La edición en línea registra los datos del certificado y su estado en TiDB.
**Abrir documento** renderiza el formato en el navegador. Para obtener una copia
PDF, usa **Imprimir → Guardar como PDF**. La huella en la bitácora en línea
corresponde al JSON del certificado al emitirlo. Los documentos anulados se
muestran con su motivo de anulación.

1. En TiDB Cloud Starter, crea una base exclusiva para la vista previa. En su
   editor SQL, selecciona esa base y ejecuta `schema_tidb.sql` completo. Crea
   un usuario para la aplicación con permisos de lectura y escritura sobre
   esa base. Conserva el host y el usuario completos del cuadro **Connect**.
2. Importa el repositorio privado en Vercel y selecciona la carpeta
   `esterilizacion_web` como **Root Directory** si el repositorio incluye
   el resto del proyecto. Si el repositorio contiene únicamente esta carpeta,
   usa la raíz. Selecciona **Flask** y deja la compilación con sus valores
   predeterminados. El punto de entrada es `main.py`.
3. Configura estas variables en el entorno **Preview** de Vercel.

   | Variable | Valor |
   |---|---|
   | `TIDB_HOST` | Host de TiDB Cloud mostrado en **Connect** |
   | `TIDB_PORT` | Puerto indicado por TiDB Cloud. Por defecto, `4000` |
   | `TIDB_DATABASE` | Base de la vista previa |
   | `TIDB_USER` | Usuario completo, incluido el prefijo si aparece |
   | `TIDB_PASSWORD` | Contraseña de ese usuario |
   | `PILOTO_USUARIO` | Usuario HTTP del piloto |
   | `PILOTO_CLAVE` | Contraseña aleatoria de al menos 20 caracteres |

   La conexión a TiDB verifica el certificado y el nombre del servidor.
   Guarda las credenciales como variables sensibles en Vercel.
4. Despliega como **Preview**. Comprueba que un visitante sin credenciales
   recibe un desafío de acceso. Ingresa luego y prueba crear un cliente,
   emitir un certificado ficticio, abrirlo, imprimirlo y anularlo. Emite
   desde dos sesiones simultáneas y confirma que cada una recibe un
   consecutivo distinto. Verifica que los datos sigan tras un nuevo despliegue.

Los Excel se generan en cada descarga y el maestro importado se conserva como
texto estructurado. La copia ZIP web se restaura en una base de TiDB recién
inicializada. Puede incluir firmas y sellos históricos de R2 y admite hasta 3,9 MB
comprimidos. Los respaldos del ejecutable local usan otro formato.

### Acceso corporativo sin contraseña de la aplicación

Conecta el dominio corporativo al proyecto de Vercel y protégelo con una
aplicación de Cloudflare Access de tipo **Self-hosted**. Usa una política
**Allow** para el grupo corporativo autorizado y su proveedor de identidad.
Configura en Vercel:

| Variable | Valor |
|---|---|
| `CF_ACCESS_TEAM_URL` | URL del equipo, como `https://mi-equipo.cloudflareaccess.com` |
| `CF_ACCESS_AUD` | Application Audience (AUD) Tag de la aplicación |

Tras un nuevo despliegue, abre el dominio protegido. Cloudflare puede pedir la
sesión corporativa; la aplicación ya no abre su cuadro de usuario y contraseña.
La URL directa de Vercel responde 403 sin un token firmado para esta aplicación.
Mientras no se configure Access, se usa el acceso compartido del piloto.

### PDF bajo demanda y correo

Activa Cloudflare Browser Run y configura `CF_BROWSER_ACCOUNT_ID` y
`CF_BROWSER_TOKEN` con un token limitado a **Browser Rendering – Edit**.
El HTML del documento se envía a ese servicio para renderizar el PDF bajo
demanda. El archivo se descarga o se adjunta al correo sin guardarse en TiDB.
El borrador se descarga en formato `.eml` para abrirlo en el cliente de correo.

Para activar el envío, añade estas variables sensibles en Vercel:

| Variable | Valor |
|---|---|
| `SMTP_HOST` | Servidor SMTP del buzón |
| `SMTP_PORT` | Puerto SSL/TLS, `465` para la cuenta de prueba de Sterinova |
| `SMTP_USER` | Cuenta remitente |
| `SMTP_PASSWORD` | Contraseña del buzón |
| `SMTP_TEST_TO` | Opcional. Único destinatario permitido en la prueba, sin copias |

El SMTP registra la aceptación del proveedor, que puede diferir de la entrega
al buzón final. Prueba el envío con datos ficticios antes de usar datos reales.

### Sello opcional en Cloudflare R2

Crea un bucket R2 privado y credenciales S3 limitadas a ese bucket. Añade
`R2_ACCOUNT_ID`, `R2_BUCKET`, `R2_ACCESS_KEY_ID` y `R2_SECRET_ACCESS_KEY` en
Vercel. Con las cuatro variables activas se pueden cargar sellos y firmas como
PNG o JPEG de hasta 2 MB. TiDB conserva el identificador SHA-256 con su
extensión. El certificado registra ese identificador al emitirlo, de modo que
un cambio de sello no modifica la imagen de certificados anteriores.
Conserva los objetos históricos en el bucket y deja desactivado el acceso público.

La copia pública trae un sello de prueba. Configura R2 para cargar un sello propio.
