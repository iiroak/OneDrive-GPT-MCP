# OneDrive-GPT-MCP

Servidor MCP para ChatGPT que conecta Outlook y OneDrive con Microsoft Graph.
Expone transporte Streamable HTTP con OAuth para clientes remotos y transporte
stdio para desarrollo local.

El nombre del proyecto es branding: el servidor mantiene tanto las funciones de
Outlook como las de OneDrive.

## Funcionalidades

- Correo: listar, buscar, leer, redactar, enviar, marcar y mover mensajes.
- Calendario: calendarios, eventos, categorías, invitaciones y migraciones.
- Carpetas y reglas: listar, crear, mover mensajes y administrar reglas.
- OneDrive: listar, buscar, leer, descargar, subir, exportar, compartir y mover
  archivos y carpetas.
- OAuth remoto MCP/PKCE y OAuth delegado de Microsoft Graph.
- Transferencia segura de archivos mediante recursos MCP temporales.
- Annotations y scopes separados para operaciones de lectura, escritura y
  destructivas.

## Transporte

El servidor remoto utiliza Streamable HTTP:

```text
https://mcp.example.com/outlook/mcp
```

El hostname y el prefijo son configurables por instalación. Los archivos de
`deploy/` son artefactos de empaquetado; la configuración de producción se
mantiene en la documentación privada de infraestructura del operador.

Para ejecutar localmente:

```bash
pnpm install
pnpm run start:http
```

El servidor stdio está disponible con:

```bash
pnpm start
```

## Estructura

```text
├── index.js                 # Registro de tools y servidor MCP stdio
├── server.js                # Transporte HTTP, OAuth remoto y health endpoint
├── admin.js                 # Adaptador de administración del servicio
├── config.js                # Configuración de Graph, OAuth y archivos
├── AGENTS.md                # Guía operativa para cambios en el repositorio
├── auth/                    # OAuth MCP y almacenamiento de tokens Graph
├── calendar/                # Calendarios y eventos de Outlook
├── email/                   # Operaciones de correo
├── folder/                  # Carpetas y movimiento de mensajes
├── rules/                   # Reglas de bandeja de entrada
├── onedrive/                # Archivos, carpetas y transferencia OneDrive
├── utils/                   # Graph API, staging y extracción de documentos
├── deploy/                  # Artefactos de empaquetado y MCP Admin
└── TOOLS.md                 # Referencia completa de tools y parámetros
```

## Configuración local

```bash
cp .env.example .env
```

Configura las credenciales de una aplicación Microsoft Entra registrada para
Microsoft Graph. El secreto debe ser el **valor** del secreto, no su identificador.

Permisos delegados principales:

- `offline_access`
- `User.Read`
- `Mail.ReadWrite`
- `Mail.Send`
- `MailboxSettings.ReadWrite`
- `Calendars.ReadWrite`
- `Files.ReadWrite`
- `Files.ReadWrite.All` (requerido por `onedrive-restore-item`; OneDrive
  Personal no acepta esa operación con el scope `Files.ReadWrite` simple)

La configuración de producción se almacena fuera del repositorio mediante MCP
Admin. No se deben commitear credenciales, tokens, claves OAuth ni archivos `.env`.

Los cambios hechos desde MCP Admin se guardan en `OUTLOOK_DATA_DIR`
(`admin-config.json`, cifrado). Si se define `ADMIN_KIT_DB_HOST`, la fuente pasa
a ser una base MariaDB propia del servicio y el archivo local queda como espejo:

| Variable | Uso |
|---|---|
| `ADMIN_KIT_DB_HOST`, `ADMIN_KIT_DB_PORT`, `ADMIN_KIT_DB_NAME`, `ADMIN_KIT_DB_USER` | Conexión |
| `ADMIN_KIT_DB_PASSWORD` | Contraseña del usuario |
| `ADMIN_KIT_DB_CA` | CA del servidor (PEM o ruta). TLS es obligatorio |
| `ADMIN_KIT_KEK` | Clave de 32 bytes en base64url que cifra la clave de datos; `nueva,antigua` para rotar |

Cada una acepta `NOMBRE_FILE` para leer el valor desde un archivo. Cada valor se
cifra con AES-256-GCM. Con la base caída al arrancar se usa el espejo y los
cambios fallan; una KEK, credencial o CA incorrecta detiene el arranque.

## Tools

La lista completa de tools, parámetros, scopes y efectos está en
[`TOOLS.md`](TOOLS.md).

Las operaciones remotas se clasifican con estos scopes:

| Scope | Uso |
|---|---|
| `outlook:read` | Lecturas de Outlook, calendario, reglas y OneDrive |
| `outlook:write` | Crear, editar, mover, subir o compartir |
| `outlook:destructive` | Borrado o acciones explícitamente destructivas |

Las tools de escritura y destrucción incluyen annotations MCP para que el cliente
pueda solicitar confirmación antes de cambiar o borrar datos.

## Transferencia De Archivos

`onedrive-read-file` extrae texto de archivos compatibles como texto plano,
Markdown, HTML, PDF, DOCX, PPTX y XLSX.

`onedrive-export-file` permite transferir bytes sin interpretar para imágenes,
audio, archivos comprimidos y documentos no compatibles.

Los archivos se guardan temporalmente con identificadores opacos y se exponen como
recursos `m365-file:///...`. Los clientes MCP compatibles pueden leerlos mediante
`resources/read`. Las descargas requieren HTTPS, allowlist de hosts, límites de
tamaño y verificación SHA-256.

## Desarrollo

Comandos disponibles:

```bash
pnpm install
pnpm start
pnpm run start:http
pnpm run inspect
```

`pnpm test` ejecuta la suite de regresión (validación de URLs Graph, rutas
OneDrive, paginación/reintentos, scopes, operaciones destructivas y monitor
asíncrono). `tests/admin-db.test.js` prueba el almacén MariaDB y solo corre con
una base desechable en `ADMIN_KIT_TEST_DB_HOST`, `_PORT`, `_NAME`, `_USER`,
`_PASSWORD` y `_CA` (PEM). Antes de desplegar, además se comprueba que `index.js` y `server.js`
cargan y que el endpoint HTTP `/health` responde.

## Agradecimientos

Este proyecto comenzó a partir de [ryaker/outlook-mcp](https://github.com/ryaker/outlook-mcp).
Se conserva la atribución correspondiente en el historial y en la licencia MIT.

## Licencia

MIT. Consulta [`LICENSE`](LICENSE).
