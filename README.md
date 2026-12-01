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

La vista previa usa un acceso compartido. Antes de usar datos reales hace falta
acceso por usuario y una migración validada del historial. El correo SMTP, las
imágenes de firma personal y la restauración ZIP están fuera de esta modalidad.
Los nombres y cargos de firmantes sí se conservan; los Excel se generan en cada
descarga y el maestro importado se conserva como texto estructurado.

### Sello opcional en Cloudflare R2

Crea un bucket R2 privado y credenciales S3 limitadas a ese bucket. Añade
`R2_ACCOUNT_ID`, `R2_BUCKET`, `R2_ACCESS_KEY_ID` y `R2_SECRET_ACCESS_KEY` en
Vercel. Con las cuatro variables activas, **Cambiar imagen de sello** acepta
PNG o JPEG de hasta 2 MB. TiDB conserva el identificador SHA-256 con su
extensión. El certificado registra ese identificador al emitirlo, de modo que
un cambio de sello no modifica la imagen de certificados anteriores.
Conserva los objetos históricos en el bucket y deja desactivado el acceso público.

La copia pública trae un sello de prueba. Configura R2 para cargar un sello propio.
