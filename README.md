# Office local POC (Ubuntu / GNOME)

Aplicación Electron que abre DOCX, XLSX, CSV, ODS, PPTX y ODP locales en Word, Excel y PowerPoint web mediante OneDrive y rclone. Los tres editores comparten la sesión, el servicio de sincronización y la pantalla de carga.

## Instalador para Ubuntu

Desde un clon limpio, instala las herramientas de compilación (`curl`, `unzip`, `dpkg-dev`) y ejecuta `./packaging/bootstrap.sh` seguido de `./packaging/build-deb.sh`. El bootstrap descarga las versiones fijadas de Electron y rclone y comprueba sus sumas SHA-256.

Descarga el instalador amd64 desde la [release v1.0.0](https://github.com/FelipeDanielH/office-web/releases/tag/v1.0.0). Si lo has compilado, estará en `dist/office-web_1.0.0_amd64.deb`. Instala el paquete descargado con doble clic o, desde esta carpeta, con el siguiente comando.

```sh
sudo apt install ./dist/office-web_1.0.0_amd64.deb
```

Abre «Office web» desde el menú de aplicaciones. El primer arranque registra los seis tipos de archivo para el usuario. Electron y rclone vienen incluidos. Ubuntu instala `python3-openpyxl` para convertir CSV cuando hace falta. Los datos personales de la instalación se guardan en `${XDG_DATA_HOME:-~/.local/share}/office-web` y el servicio se llama `office-web-sync.service`. La sesión debe iniciarse en la instalación. El paquete se genera con `./packaging/build-deb.sh` y excluye la sesión y los documentos de prueba.

## Formatos adicionales

- **Excel** abre XLSX, CSV y ODS. Un CSV se representa mediante un libro XLSX privado en OneDrive y sus cambios se exportan automáticamente al CSV original. Conserva datos, separador y codificación cuando es posible. Los números con ceros iniciales se importan como texto. El CSV admite una sola hoja y almacena valores, por lo que el formato visual del libro permanece en OneDrive. Si se añaden hojas o faltan resultados de fórmulas, se pausa la exportación para conservar el original.
- **PowerPoint** abre PPTX y ODP. **Word** abre DOCX.

Pruebas con Microsoft 365 real confirmaron la apertura del editor (CSV 5,78 s, ODS 5,84 s, ODP 6,21 s), la sincronización en ambas direcciones y la reutilización de cada vínculo. El conversor CSV se ejecuta únicamente cuando hay contenido que transferir. En desarrollo requiere `openpyxl` para Python 3.

## Inicio de Office

El lanzador «Office web» y el comando `./launch.sh` abren el panel central con acceso a las páginas oficiales de Word, Excel, PowerPoint y OneDrive. Las tres primeras permiten crear documentos en Microsoft 365. El botón «Abrir archivo local» conserva el flujo de sincronización de DOCX, XLSX y PPTX. Los lanzadores individuales abren cada página oficial cuando se usan sin archivo. El panel está hecho con HTML y CSS locales, sin dependencias adicionales.

La prueba de navegación desde el panel confirmó las páginas de los cuatro servicios y los controles de creación de Word, Excel y PowerPoint. El panel apareció en 331 ms, en una prueba de este equipo.

## OneDrive

El lanzador «OneDrive web» abre directamente https://onedrive.live.com/my para organizar los archivos de la nube con la misma sesión de Microsoft y una pantalla de carga propia. También se puede abrir desde Archivo → Abrir OneDrive o mediante `./launch.sh --onedrive`. Esta ventana accede a la web sin iniciar una sincronización de documentos locales. La navegación a `/my` se verificó en 4,83 s en este equipo.

## Prueba

1. Usa un documento DOCX, un XLSX o un PPTX propio de prueba. Los ejemplos de esta sección usan los nombres `Prueba Word local.docx`, `Prueba Excel local.xlsx` y `Prueba PowerPoint local.pptx`. Los documentos de prueba se excluyen de Git. Ejecuta `./install.sh` para registrar las asociaciones si trabajas desde el código fuente.
2. En el primer uso, inicia sesión y autoriza OneDrive dentro de Electron. La app continúa automáticamente hacia el editor correspondiente. Si Microsoft solicita acceso otra vez al abrir Word, usa la misma cuenta.
3. Edita el archivo y espera a que el editor indique que ha guardado los cambios.
4. En unos segundos, el título de la ventana indicará «DOCX/XLSX/PPTX local actualizado». Puedes comprobar el contenido desde una terminal.

   ```sh
   unzip -p 'Prueba Word local.docx' word/document.xml
   ```

## Harness breve para 6.2 Sol

Con la sesión de Microsoft iniciada y la app cerrada, ejecuta este comando desde la carpeta del proyecto.

```sh
.runtime/electron/electron harness.js "Prueba Word local.docx"
.runtime/electron/electron harness.js "Prueba Excel local.xlsx"
.runtime/electron/electron harness.js "Prueba PowerPoint local.pptx"
```

El harness abre el editor correspondiente, detecta su superficie de edición y las pestañas de la cinta cada 500 ms y cierra la ventana automáticamente. Mide desde el arranque de Electron hasta esa detección y desde la petición de cierre hasta el evento `closed`. La red y el estado de sesión influyen en el resultado.

| Prueba con el mismo DOCX | Apertura | Cierre |
| --- | ---: | ---: |
| Versión anterior | 13,75 s | 8,19 s |
| Optimizada, servicio activo | 5,31 s | 74 ms |
| Optimizada, arrancando el servicio | 5,80 s | 84 ms |
| Optimizada, con pantalla de carga y servicio activo | 5,82 s | 165 ms |

En la comparación de la pantalla de carga, la misma versión sin la vista temporal detectó los controles de Word en 5,85 s. La retirada automática de la pantalla también se comprobó con Word listo.

| Validación de Office con servicio activo | Apertura | Cierre |
| --- | ---: | ---: |
| Word | 6,46 s | 218 ms |
| Excel | 4,24 s | 27 ms |
| PowerPoint | 4,96 s | 129 ms |

Pruebas con OneDrive real y archivos temporales confirmaron la descarga automática al archivo local (Excel en 6 s y PowerPoint en 5 s), la subida de cambios locales al reabrir y la reutilización del mismo vínculo.

Para comprobar la persistencia, edita con doble clic, espera el guardado de Word y cierra. Verifica el texto local con `unzip -p` y vuelve a abrir. Debe conservar el contenido y el mismo documento de OneDrive.

## Implementación y límites de la POC

- `office-formats.js` centraliza los formatos, MIME y controles de edición de Word, Excel y PowerPoint. La asociación distingue cada aplicación con el mismo ejecutable.

- `main.js` abre el enlace guardado si la copia local sigue intacta. El cierre normal deja el último guardado a cargo del servicio. Archivo → Salir y detener sincronización comprueba los documentos abiertos antes de detenerlo.
- `loading.html` y `loading.js` muestran una pantalla de carga local con animación CSS indeterminada mientras el editor se abre en paralelo. La vista temporal se libera al detectar los controles de edición o una pantalla de acceso de Microsoft. Se retira como máximo 30 s después de iniciar la navegación al editor.
- `mirror.js` usa rclone para OAuth y Microsoft Graph para los archivos. Comprueba la versión remota con ETag. Cuando cambia, descarga el archivo en un archivo temporal y reemplaza el original de forma atómica. Si ambas versiones cambiaron, pausa la escritura. Cada ruta conserva un vínculo en `.state/links`. Límite de 50 MB por archivo.
- `sync-service.js` consulta OneDrive cada 5 s durante la edición y el primer minuto de inactividad. Después aumenta el intervalo hasta 5 min. Reabrir el archivo reactiva la comprobación inmediata. El servicio se detiene con `systemctl --user stop word-local-poc-sync.service` y vuelve a arrancar al abrir un archivo compatible.
- Los binarios y la sesión personal están en `.runtime` y `.state`, excluidos de Git. La autorización solicita `Files.ReadWrite` en OneDrive y `offline_access` para conservar la sesión. Usa una cuenta de pruebas si quieres limitar su alcance.

En este Ubuntu se utiliza el helper de sandbox de Chromium instalado por Microsoft Edge. Los errores de arranque se registran en `.state/launch.log`.

Puedes abrir directamente un DOCX, XLSX o PPTX sin cambiar su asociación mediante `./launch.sh "/ruta/al/archivo.docx"`.

Estos comandos recuperan las asociaciones anteriores.

```sh
xdg-mime default "$(cat .state/previous-default)" application/vnd.openxmlformats-officedocument.wordprocessingml.document
xdg-mime default "$(cat .state/previous-default-xlsx)" application/vnd.openxmlformats-officedocument.spreadsheetml.sheet
xdg-mime default "$(cat .state/previous-default-pptx)" application/vnd.openxmlformats-officedocument.presentationml.presentation
```
