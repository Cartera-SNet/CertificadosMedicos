# Manual de usuario — Certificaciones Médicas v2.1

## Qué es
Página web que genera en bloque los certificados médicos SOAT con los datos de Esculapio. Entrega un ZIP con un PDF por caso y un reporte en Excel.

## Novedades de la 2.1
- Hasta 4 empresas procesando a la vez, cada una en su pestaña.
- «Reanudar» sigue donde quedó y reintenta los casos con error.
- Los procesos y sus ZIP se borran solos a los 3 días.
- Más seguridad en el ingreso.

## Primer uso
1. Abre la página y escribe tu usuario y contraseña de Esculapio.
2. Elige el servidor y pulsa **Conectar**.
3. Elige la empresa y pulsa **Ingresar al Bot**.

## Cómo se usa

| Quieres | Haz esto |
|---|---|
| Procesar una empresa | Sube el Excel y pulsa **Iniciar proceso** |
| Procesar otra a la vez | Abre la página en otra pestaña, elige la empresa con **Cambiar**, sube su Excel y pulsa **Iniciar proceso** |
| Detener | **Detener** |
| Seguir uno detenido o interrumpido | **Reanudar**, en el aviso azul |
| Bajar el resultado | **Descargar ZIP** |
| Borrar el proceso de esta pestaña y su ZIP | La papelera |
| Usar la pestaña para otro proceso | **Limpiar**. El anterior no se borra |

Cerrar una pestaña no detiene el proceso. Para volver a verlo, reabre la pestaña con Ctrl + Shift + T.

### El archivo de casos
Descárgalo con **Plantilla** y borra las dos filas de ejemplo. La columna `NoCuenta` es obligatoria y `NoFactura` es opcional. Las filas idénticas se omiten. Si dos cuentas tienen la misma factura, el segundo PDF termina en `_2`.

## Reglas
- Una empresa solo puede tener un proceso a la vez, aunque lo inicie otra persona.
- Hay un máximo de 4 procesos a la vez entre todos los usuarios.
- Cada persona ve solo sus procesos.

## Dónde quedan los archivos
En el servidor, hasta 3 días después de terminar. **Descarga el ZIP apenas termine:** si la página se vuelve a publicar o se reinicia, puede perderse antes.

## Problemas frecuentes

| Mensaje | Qué hacer |
|---|---|
| Esta empresa ya tiene un proceso en curso | Espera a que termine. Puede ser de otra persona |
| Hay 4 procesos en curso | Espera a que termine uno |
| Usuario o contraseña incorrectos | Corrígelos. Con 5 fallos se bloquea 15 minutos |
| Esculapio no responde | Intenta en unos minutos |
| Sin certificado médico registrado | Esculapio no entregó certificado para esa cuenta |
| Tu sesión venció | Ingresa de nuevo. Los procesos en curso siguen |
| Aparece una «Referencia» | Envíala a soporte: con ella se encuentra el error |

## Seguridad
- La cuenta se comprueba en Esculapio cada vez que ingresas.
- La contraseña no se guarda en archivos ni en el registro. Viaja cifrada en la sesión, que dura 8 horas.
- Si un médico no tiene firma, el PDF sale sin firma. Revísalo antes de radicar.

## Para quien modifique el código
- `app.py`: todo el funcionamiento. `templates/`: pantallas. `logjson.py`: registro. `gunicorn.conf.py`: servidor.
- Debe correr con **un solo** proceso de gunicorn: el avance está en su memoria.
- Pruebas (en Linux; en Windows se omiten las del servidor): `python -m unittest discover -s tests`
- En un equipo local: `iniciar.bat`. Publicación y registro: `docs/railway.md`.
- Las pruebas usan un Esculapio simulado. La versión 2.1 no se ha probado aún con el Esculapio real.
