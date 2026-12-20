# Office web

![Panel de Office web](docs/home.png)

**Microsoft 365 web, integrado en el escritorio de Ubuntu.** Abre Word, Excel, PowerPoint y OneDrive desde un panel común y edita archivos locales con sus editores web oficiales.

## Qué puedes hacer

- Crear documentos en Microsoft 365 y organizar tus archivos en OneDrive.
- Abrir documentos locales con doble clic y guardar automáticamente los cambios en el archivo original.
- Reutilizar el mismo documento de OneDrive al volver a abrirlo, con sincronización en segundo plano y detección de conflictos.
- Disfrutar de pantallas de carga personalizadas y un arranque y cierre rápidos.

| Aplicación | Formatos locales |
| --- | --- |
| Word | DOCX |
| Excel | XLSX, CSV, ODS |
| PowerPoint | PPTX, ODP |

## Instalación rápida

1. Descarga [**Office web para Ubuntu (AMD64)**](https://github.com/FelipeDanielH/office-web/releases/latest).
2. Abre el archivo `.deb` con el instalador de aplicaciones de Ubuntu o ejecuta desde la carpeta donde lo descargaste:

   ```bash
   sudo apt install ./office-web_1.0.0_amd64.deb
   ```
3. Busca **Office web** en el menú de aplicaciones. Inicia sesión con tu cuenta Microsoft personal y autoriza OneDrive cuando abras tu primer archivo local.

Necesitas Ubuntu de 64 bits, una conexión a Internet y una cuenta Microsoft. El instalador incluye Electron y rclone, y registra las asociaciones de archivos en el primer arranque.

## Cómo se sincroniza

Al abrir un archivo local, Office web crea un vínculo privado en OneDrive. Los guardados del editor se descargan automáticamente, incluso después de cerrar la ventana. Si ambas copias cambian, la sincronización se pausa para conservarlas.

El límite local es de 50 MB por archivo. Los CSV conservan sus datos mediante un XLSX remoto, con las limitaciones de un formato de una sola hoja sin estilos. Las credenciales se guardan localmente. El repositorio excluye tus datos personales.

## Compilar desde el código

Instala `curl`, `unzip` y `dpkg-dev`. Después ejecuta:

```bash
./packaging/bootstrap.sh
./packaging/build-deb.sh
```

El instalador aparecerá en `dist/`.

> Proyecto independiente que integra los editores web oficiales de Microsoft 365.
