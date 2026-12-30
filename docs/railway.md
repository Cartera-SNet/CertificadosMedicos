# Publicación en Railway — v2.1

## Antes de publicar
Publicar corta los procesos en curso y puede borrar los ZIP. Hazlo cuando nadie esté procesando.

## Variables

| Variable | Para qué | ¿Obligatoria? |
|---|---|---|
| `CM_API_KEY` | Clave de Esculapio | Sí |
| `SECRET_KEY` | Protege las sesiones. 32 caracteres o más, al azar | Sí. Sin ella, cada reinicio cierra las sesiones |
| `B2_KEY_ID`, `B2_APP_KEY`, `B2_BUCKET`, `B2_ENDPOINT` | Copia del ZIP en Backblaze | No |
| `CM_MAX_PROCESOS` | Procesos a la vez, de 1 a 8 (4) | No |
| `CM_DIAS_RETENCION` | Días antes de borrar, de 1 a 30 (3) | No |
| `CM_VERIFICAR_SSL` | `1` verifica el certificado de Esculapio. Recomendado si funciona | No |
| `LOG_LEVEL` | `INFO` o `DEBUG` | No |

Deja una sola réplica: el avance vive en la memoria del servicio.

## Limpieza
Corre al arrancar y cada hora. En Backblaze solo borra lo que está en `certificaciones-medicas/`; la clave necesita permiso para listar y borrar. Mientras Railway tenga dormido el servicio no hay limpieza: ocurre cuando alguien vuelve a entrar.

## Cómo leer el log
Cada línea es un JSON. Campos: `level`, `message`, `requestId`, `user`, `method`, `path`, `status`, `cause` (motivo real), `hint` (qué revisar) y `proceso`.

Filtros en Railway: `@level:error` · `@level:warn` · `@requestId:<referencia de la pantalla>` · `@proceso:<id>` · `@integration:backblaze`

| Mensaje | Causa | Qué hacer |
|---|---|---|
| `ARRANQUE FALLIDO: ...` | Puerto o disco | Sigue el `hint` |
| `Falta CM_API_KEY` | Variable sin crear | Créala |
| `Falta SECRET_KEY o es muy corta` | Variable sin crear | Créala |
| `Esculapio no aceptó el ingreso` | Contraseña errada; si les pasa a todos, `CM_API_KEY` vencida | Revisa la clave |
| `No se pudo validar el ingreso` | Esculapio caído o sin red | Espera e intenta de nuevo |
| `No se pudo copiar el ZIP a Backblaze` | Con `SignatureDoesNotMatch`, `B2_APP_KEY` no es la de `B2_KEY_ID` | Crea una clave nueva y cambia las dos variables |
| `Proceso interrumpido` | Suele ser disco lleno | Revisa `cause` |
| `... 500: No se pudo completar la acción` | Error del programa | Revisa `cause` y `stack` |

Códigos de salida: `3`, fallo de arranque; `1`, error sin capturar. Railway reinicia hasta 3 veces.
