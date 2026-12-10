# Cuadro de Mando Personal

Aplicación web de gestión y seguimiento de finanzas personales, diseñada para ejecutarse en un servidor propio, como Synology NAS.

Permite centralizar la información económica personal, consultar movimientos, gestionar gastos y controlar la evolución financiera mediante una interfaz web.

## Características

- Gestión de finanzas personales.
- Excel como fuente principal de datos.
- Importación y lectura de archivos Excel.
- API PHP para consultar y guardar información.
- Panel de control con información financiera.
- Ejecución en servidores NAS Synology.
- Almacenamiento local de los datos.

## Datos de demostración

La aplicación incluye saldos, gastos, movimientos y una nómina ficticios para mostrar sus pantallas. No corresponden a cuentas ni personas reales.

## Demo pública con GitHub Pages

GitHub Pages publica archivos estáticos y no ejecuta PHP. La demo detecta GitHub Pages y funciona en modo local: sus cambios se guardan únicamente en el almacenamiento del navegador de cada visitante. No hay un servidor compartido ni se envían datos a una API. El botón **Restablecer demo** recupera los datos ficticios iniciales.

Para publicarla:

1. Sube el contenido del repositorio a GitHub.
2. En el repositorio, abre **Settings → Pages**.
3. En **Build and deployment**, elige **Deploy from a branch**, selecciona `main` y la carpeta `/ (root)`, y guarda.
4. Cuando GitHub indique que está publicada, abre la dirección `https://TU-USUARIO.github.io/NOMBRE-DEL-REPOSITORIO/`.

La demo pública oculta la conexión con Excel local y la importación de nóminas PDF, que requieren un servidor PHP. La importación bancaria no se ofrece en la cabecera de la demo. Las bibliotecas visuales se cargan desde CDN, por lo que el navegador necesita conexión a Internet.

GitHub Pages sirve la interfaz de demostración, no la API PHP. Para usar la aplicación con Excel en un Synology, instala el proyecto en tu servidor privado y protege todas las rutas de la API. No publiques datos reales ni expongas esa instalación directamente a Internet.

## Tecnologías

- HTML, CSS y JavaScript.
- PHP 7.4 o superior compatible.
- Composer.
- PhpSpreadsheet.
- Microsoft Excel como formato de almacenamiento.

## Requisitos

- Servidor web con soporte PHP.
- PHP 7.4 o superior.
- Extensiones PHP ZipArchive y DOM.
- Composer.
- Permisos de lectura y escritura en el directorio de datos.

## Instalación

1. Descargar o clonar el repositorio.
2. Copiar los archivos al directorio web del servidor.
3. Instalar las dependencias PHP mediante Composer:

   ```bash
   composer install
   ```

4. Preparar el directorio de datos y configurar el archivo Excel correspondiente.
5. Configurar los permisos de lectura y escritura para el usuario del servidor web.
6. Acceder a la aplicación desde el navegador. Esta instalación requiere PHP; GitHub Pages solo sirve la demo estática.

## Privacidad y seguridad

Esta aplicación está diseñada para gestionar información financiera personal.

- No se incluyen extractos bancarios ni datos financieros personales en el repositorio.
- Cada usuario debe utilizar sus propios archivos de datos.
- Se recomienda mantener los datos fuera del directorio público cuando la arquitectura de la aplicación lo permita.
- Se recomienda realizar copias de seguridad periódicas.
- No se deben publicar credenciales ni información personal.
- La API todavía no implementa autenticación ni protección CSRF propias. No expongas una instalación con datos reales a Internet hasta proteger todas sus rutas y completar la revisión de seguridad.

## Licencia

Este proyecto se distribuye bajo licencia MIT.

Consulta el archivo LICENSE para conocer las condiciones de uso y distribución.
