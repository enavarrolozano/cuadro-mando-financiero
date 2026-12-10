# Cuadro de mando financiero

Aplicación web para visualizar y gestionar información financiera personal mediante un panel sencillo. El proyecto combina una demo pública con datos ficticios y una instalación privada que puede utilizar Excel y PHP.

**[🚀 Abrir la demo pública](https://enavarrolozano.github.io/cuadro-mando-financiero/)** · [Ver el código fuente](https://github.com/enavarrolozano/cuadro-mando-financiero)

![Pantalla principal de la demo](images/home.png)

![Registro de saldos](images/saldos.png)

![Gestión de gastos del vehículo](images/vehiculo.png)

## Demo pública

La demo se publica con GitHub Pages y funciona directamente en el navegador:

- Incluye saldos, gastos, movimientos y una nómina de ejemplo. Todos los datos son ficticios.
- Permite explorar las pantallas y probar cambios. Estos se guardan en el almacenamiento local de ese navegador y no se envían a un servidor.
- **Restablecer demo** recupera los datos de ejemplo.
- GitHub Pages no ejecuta PHP. Por eso, las funciones que requieren el servidor —como vincular un Excel local o importar nóminas PDF— no están disponibles en la demo.

## Funcionalidades

- Resumen visual de saldos y evolución financiera.
- Registro de saldos, gastos, aportaciones y suscripciones.
- Consulta y clasificación de movimientos.
- Seguimiento de nóminas y gastos del vehículo.
- Exportación de una copia Excel desde la interfaz.

## Tecnologías

- HTML, CSS y JavaScript.
- PHP 7.4 o superior.
- PhpSpreadsheet y Composer.
- Excel como formato de datos para la instalación privada.

## Instalación privada

Para usar la aplicación con PHP en un servidor propio, como Synology:

1. Descarga o clona el repositorio en el servidor web.
2. Instala las dependencias con `composer install`.
3. Activa las extensiones PHP `ZipArchive` y `DOM`.
4. Prepara `datos/finanzas_2026.xlsx` con tus propios datos y configura los permisos necesarios para el usuario de Web Station.
5. Abre la aplicación desde la dirección de tu servidor.

La importación de nóminas PDF necesita además que el servidor permita ejecutar `pdftotext`.

## Seguridad y privacidad

- No se incluyen extractos, nóminas ni libros Excel personales en este repositorio.
- La demo pública utiliza datos sintéticos; sus cambios permanecen en el navegador de cada visitante.
- La API PHP no implementa autenticación ni protección CSRF propias. Mantén la instalación con datos reales detrás de una capa de acceso privada —por ejemplo, VPN o control de acceso del servidor— y no la expongas directamente a Internet.
- Protege también los directorios de datos, documentos y copias de seguridad frente al acceso web directo.

## Licencia

Este proyecto se distribuye bajo licencia MIT. Consulta el archivo [LICENSE](LICENSE).
