# Automatización de bases de datos por Telegram

Proyecto en desarrollo para consultar y modificar bases de datos mediante mensajes enviados a un bot de Telegram. La automatización se construye con n8n y puede apoyarse en scripts Python y otros archivos del proyecto.

## Estado

En desarrollo. Este repositorio sirve para versionar el workflow de n8n y el código fuente que lo acompaña. Los archivos de despliegue Docker y las bases de datos locales se mantienen fuera del repositorio.

## Contenido esperado

- `workflows/`: workflows exportados de n8n en formato JSON.
- `scripts/`: código Python usado por el workflow, si corresponde.
- Otros archivos `.yml` necesarios para el proyecto, después de revisar que no contengan secretos.

## Requisitos

- Una instancia de n8n.
- Un bot de Telegram y sus credenciales configuradas en n8n.
- Acceso a la base de datos que se quiera consultar o modificar.
- Python y las dependencias que requieran los scripts, si se usan.

## Configuración general

1. Importa el workflow JSON en n8n.
2. Configura en n8n las credenciales del bot de Telegram y de la base de datos.
3. Ajusta las conexiones y rutas de los scripts para tu entorno.
4. Prueba las operaciones con una base de datos de desarrollo y datos de prueba antes de usarlas con información real.

Los archivos de Docker no están incluidos. La configuración concreta de despliegue debe mantenerse en el entorno privado donde corre n8n.

## Seguridad

No guardes en GitHub el token del bot de Telegram, claves API, contraseñas, archivos `.env`, credenciales, volcados ni bases de datos con información real. Mantén los secretos en las credenciales de n8n o en variables de entorno configuradas en el servidor.

Antes de publicar un workflow exportado, revisa que no tenga tokens o contraseñas escritos directamente en los parámetros de los nodos. El `.gitignore` evita añadir archivos comunes de secretos, datos locales, Docker y archivos compilados de Python, pero no detecta secretos incrustados dentro de archivos que sí se versionan.
