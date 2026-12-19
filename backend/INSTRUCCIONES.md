# Backend de prueba · cómo instalarlo en tu cuenta

Tiempo estimado: 10 minutos. Costo: $0.

El correo mensual del admin ya te llega a tu Gmail, así que el script lo puede leer ahí mismo, igual que después lo leerá en Enviados de la cuenta del edificio. No hay que reenviar nada.

## 1. Crear el proyecto

1. Entra a <https://script.google.com> con tu cuenta y haz clic en **Nuevo proyecto**.
2. Ponle de nombre "App edificio".
3. Borra lo que viene en `Código.gs` y pega completo el contenido de `Code.gs`.
4. Guarda con Ctrl+S.

## 2. Primera ejecución

1. Arriba, en el selector de funciones, elige **procesarCorreos** y haz clic en **Ejecutar**.
2. Google pide permisos para Gmail, Planillas y Drive. Como el script es tuyo y no está publicado, aparece el aviso "Google no ha verificado esta app". Haz clic en **Configuración avanzada** y luego en **Ir a App edificio**.
3. Cuando termine, abre **Registro de ejecución**. Ahí aparece cuántos correos procesó y el link a la planilla.

## 3. Qué deberías ver en la planilla "App edificio · datos"

| Pestaña | Contenido |
| --- | --- |
| Informes | Una fila por mes: totales, fecha de emisión y correo de origen |
| Egresos | Cada gasto con proveedor, N° de documento, N° de egreso y monto |
| Cobros | Lo que se cobró a cada depto, ítem por ítem |
| Pagos | Boleta, fecha y monto del pago informado de cada depto |
| Gas | Lecturas de medidores y cobro de agua caliente por depto |
| Fondos | Movimientos del fondo de reserva y del fondo de reparaciones |
| Alertas | Lo que no cuadra (en noviembre 2026: boleta 885 repetida, boleta 886 faltante, cuenta de ahorro en $0, etiqueta "Octubre 2025") |
| Codigos | Un código al azar por depto para entrar a la app |
| Procesados | Correos ya leídos, para no duplicar |

Además se crea en tu Drive la carpeta **App edificio · Respaldos**, con una subcarpeta por mes y los Word originales.

Si hay correos de meses anteriores en tu Gmail (hasta 400 días atrás), también los procesa. Si un mes se vuelve a procesar, se reemplaza y no se duplica.

## Actualizar el código

Cuando haya una versión nueva de `Code.gs`, reemplaza todo el contenido en el editor y guarda. Después ejecuta primero **reiniciar**, que limpia los datos leídos sin tocar los códigos, y luego **procesarCorreos**.

## 4. Que corra solo (opcional)

En el menú izquierdo, abre **Activadores** (el ícono del reloj) y haz clic en **Agregar activador**. Elige `procesarCorreos`, la fuente "Según tiempo" y la frecuencia "Diario". Así, cuando llegue el correo del mes, la planilla se actualiza sola.

## 5. Probar la API para la web (opcional)

1. Haz clic en **Implementar**, luego en **Nueva implementación** y elige el tipo **Aplicación web**.
2. En "Ejecutar como" deja **Yo**, y en "Quién tiene acceso" elige **Cualquier usuario**.
3. Copia la URL y ábrela agregando `?codigo=` más el código de tu depto, que está en la pestaña Codigos.
4. Deberías ver los datos del último mes en formato JSON. Esa es la puerta que usará la web.

## 5b. Subir boletas y respaldos

1. Pega el `Code.gs` nuevo, guarda y ejecuta **reiniciar** y después **procesarCorreos**. Así se crean dos pestañas nuevas:
    - **CodigosCarga:** un código para el comité (empieza con C-) y otro para el admin (empieza con A-). Son los únicos que pueden subir archivos. Los códigos de depto solo sirven para ver.
    - **Registro:** la bitácora de cada subida, con fecha, quién, mes, egreso y link.
2. Publica la página:
    - Si ya habías hecho el paso 5, ve a **Implementar**, luego **Administrar implementaciones**, haz clic en el lápiz, elige **Versión: Nueva versión** e **Implementar**. La URL se mantiene.
    - Si no lo habías hecho, sigue el paso 5 completo.
3. Abre la URL de la app web y agrégale `?vista=subir` al final. En el celular, guárdala en la pantalla de inicio.
4. Ingresa el código de carga, elige el mes y el egreso, y saca una foto o elige un PDF. Si el documento no corresponde a un egreso de la lista (por ejemplo, la cotización de la caldera o un gasto de los fondos), elige **Otro** y escribe qué es.

Qué pasa por detrás:

- El archivo queda en Drive, en `App edificio · Respaldos / AAAA-MM / Boletas`, con un nombre ordenado y visible para cualquiera que tenga el link.
- El link se anota en la columna **respaldo** de la pestaña Egresos. Si se reprocesan los correos, los links se recuperan desde Registro, así que no se pierden.
- Desde la página no se puede borrar ni reemplazar nada. Si se sube algo equivocado, se corrige directamente en Drive y queda en el historial.

## 6. Pasarlo a la cuenta del edificio

Repite los pasos 1 a 4 con la sesión iniciada en la cuenta del edificio. No hay que cambiar nada en el código, porque la búsqueda de Gmail ya incluye Enviados. Después puedes borrar el proyecto de prueba de tu cuenta.

## Qué tener en cuenta

- El script solo lee correos que tengan un adjunto .docx y digan "gastos comunes". No modifica ni borra nada en Gmail.
- Si el admin cambia el formato de su Excel, alguna pestaña puede quedar vacía. En ese caso, revisa la pestaña Alertas y avísame para ajustar el lector.
- Las boletas y facturas de respaldo no vienen en el correo. Eso se resuelve aparte, con el comité.

## 7. Versión 8: la web nueva (Inicio, Mi depto, Edificio, Meses, Pendientes)

1. Pega el `Code.gs` nuevo completo y guarda. No hace falta reiniciar ni volver a procesar correos.
2. Ejecuta una vez **procesarCorreos** (o cualquier función) para que se creen las pestañas nuevas:
    - **Anuncios:** los avisos que publica el comité o el admin. Para ocultar uno, escribe `no` en la columna *visible*.
    - **Respuestas:** cada respuesta o cierre de una pregunta (alerta). Vale la última de cada pregunta; nada se borra.
3. Ve a **Implementar → Administrar implementaciones**, lápiz, **Versión: Nueva versión**, **Implementar**. La URL no cambia.
4. Abre `app-edificio-prototipo.html` y entra con el código de tu depto.

## 8. Versión 9: menú lateral, Inicio nuevo, vecinos y documentos

1. Pega el `Code.gs` nuevo, guarda, ejecuta **procesarCorreos** una vez y haz **Nueva versión** de la implementación.
2. Se crean tres cosas:
    - Pestaña **Residentes**: viene llena con los nombres del último aviso. Corrígela a mano (una fila por persona: depto, nombre, propietario/arrendatario/residente).
    - Pestaña **Config**: por ahora no se usa (el plazo de pago se calcula solo: último día del mes en que llega el aviso).
    - En Drive, la carpeta **App edificio · Documentos** con **Actas** y **Otros**, visibles para quien tenga el link. Lo que subas ahí aparece en la app.

## 9. Versión 10: cada depto edita sus residentes

Pega el `Code.gs` nuevo, guarda y haz **Nueva versión** de la implementación. No hay pestañas nuevas: la app escribe en **Residentes**, solo en las filas del depto que entró con su código.

## 10. Versión 11: avisar pago, datos para transferir

1. Pega el `Code.gs` nuevo, guarda y haz **Nueva versión** de la implementación.
2. Al abrir la app por primera vez se crean:
    - Pestaña **PagosAvisados**: cada aviso de pago de un depto (monto, fecha, link al comprobante). La columna *estado* dice `avisado`; el comité puede cambiarla a `confirmado` cuando el aviso del admin lo refleje.
    - En **Config**, filas nuevas para los datos de transferencia: banco, tipoCuenta, numeroCuenta, titular, rut, correo. Complétalas en la columna *valor* y aparecen en Mi depto.
3. Los comprobantes quedan en Drive, en `App edificio · Respaldos / AAAA-MM / Comprobantes de pago`.

## 11. Versión 12: transferencias leídas del correo

1. Pega el `Code.gs` nuevo, guarda y haz **Nueva versión** de la implementación.
2. Ejecuta `procesarCorreos` una vez a mano (pedirá permiso de nuevo si cambió algo). Desde ahí corre solo con el activador que ya tienes.
3. Se crean:
    - Pestaña **Transferencias**: cada aviso de "transferencia recibida" de los bancos (Santander, BancoEstado, BCI, Falabella, Security, Chile, Itaú, Scotiabank, BICE, Tenpo, Mercado Pago, MACH), con quién, cuánto, cuándo, mensaje y depto. La columna *como* dice si el depto salió de un pagador conocido, del mensaje ("GC depto 201") o si está *por asignar*.
    - Pestaña **Pagadores**: nombre de quien transfiere → depto. La llena el comité desde la app (Pendientes → Transferencias por asignar) o a mano. Usa `ninguno` para quien transfiere a la cuenta pero no por gasto común.
    - En **Config**, la fila `transferenciasTodas`.
4. Cuenta de prueba (personal): deja `transferenciasTodas` vacío. Así solo se guardan transferencias cuyo mensaje nombra un depto o dice gasto común/GC/edificio/Holanda, o que vienen de un pagador ya conocido. El resto de tus transferencias personales se ignora.
5. Cuenta del edificio: pon `si` en `transferenciasTodas`. Ahí todo lo que llega es del edificio.
6. Los vecinos solo ven las transferencias de su propio depto. Los nombres de quienes transfieren solo se ven en modo comité.
7. Solo se leen correos de los últimos 90 días. Lo que se procesó no se vuelve a procesar.

## 12. Versión 13: la app servida desde Apps Script (para probar en el celular)

1. En el editor de Apps Script: **Archivo (+) → HTML**, nómbralo `app` (sin .html). Borra lo que trae y pega el contenido completo de `app-edificio-prototipo.html`.
2. Pega el `Code.gs` nuevo, guarda y haz **Nueva versión** de la implementación.
3. Abre la URL de la app web agregando `?vista=app` al final:
   `https://script.google.com/macros/s/…/exec?vista=app`
4. Entra con el código de tu depto. En el celular: menú del navegador → **Agregar a pantalla de inicio**.
5. Cada vez que cambie la app, se repite el paso 1 (reemplazar el contenido de `app`) y Nueva versión.

Google muestra arriba una franja gris ("creada por un usuario de Google Apps Script"). No se puede quitar; desaparece cuando la pasemos a GitHub Pages.

## 13. Versión 14: un usuario por persona, y preguntas ordenadas

1. Pega el `Code.gs` nuevo, guarda y haz **Nueva versión**. Abre la app nueva (`app-edificio-prototipo.html`).
2. Se crea la pestaña **Personas** (una fila por persona: código, nombre, depto, tipo, rol, activo).
3. **Tu primer usuario:** en la app escribe el código de tu depto (el mismo de siempre, pestaña Codigos). Ya no deja entrar: te pide crear tu usuario y te da tu código personal. Desde ahí entras con ese.
4. **Comité:** cuando los 3 del comité hayan creado su usuario, en la pestaña Personas cambia su columna *rol* a `comite`. Ya no necesitan el código C-.
5. **Admin:** agrega una fila a mano en Personas con su *nombre* y *rol* = `admin` (depto vacío) y ejecuta la función `completarCodigos`. En Ejecuciones → registro aparece su código; pásaselo.
6. Los vecinos nuevos se crean solos: el comité les da el código del depto (lo ve en Pendientes → Usuarios). Si alguien se muda, el comité quita sus usuarios y toca **Cambiar código**.
7. Nadie puede nombrarse comité o admin desde la app: eso solo se cambia en la planilla.

**Preguntas:** ahora tienen tipo.
- *Esperan al admin*: lo que no cuadra con plata o documentos. Todos las ven. El admin responde desde la app.
- *Revisión del comité*: diferencias técnicas o chicas. Solo las ve el comité, que decide "Preguntar al admin" o "Descartar".
- *Informativas*: datos llamativos sin acción (ej. consumo atípico).
- Las deudas ("Sin pago") ya no son preguntas: se ven en Deptos y vecinos.

## 14. Arreglos (v15)

Nueva sección para lo que hay que reparar, desde que alguien lo avisa hasta que se paga.

**Para activarlo:** pega el `Code.gs` nuevo, guarda y haz **Implementar > Administrar implementaciones > Editar > Nueva versión**. Las hojas `Arreglos` y `ArreglosEventos` se crean solas la primera vez que alguien abre la app.

**Cómo funciona:**
- Cualquier persona con usuario puede avisar un problema (título, detalle y una foto opcional) y comentar o agregar fotos.
- El comité y el admin agregan cotizaciones (proveedor, monto y PDF o foto) y marcan el trabajo como hecho.
- Solo el comité aprueba (elige la cotización y de dónde sale la plata: fondo de reparaciones, fondo de reserva, gasto común o cuota extraordinaria) y descarta. El pago lo registran el comité o el admin.
- Etapas: reportado → cotizando → aprobado → hecho → pagado (o descartado).
- **¿Es este el pago?** La app busca en los informes del admin, desde 3 meses antes del aviso, un gasto de fondo o un egreso con el mismo monto (±1% o $1.000). El comité confirma con un toque y el arreglo queda pagado con esa referencia.
- Atajo: registrar el pago cierra el arreglo aunque no haya pasado por las otras etapas. Al crear un arreglo, el comité o el admin pueden marcar "Ya se hizo y se pagó" y queda cerrado de inmediato, con monto, proveedor, fondo y mes.

**Archivos:** quedan en Drive, en `App edificio · Respaldos/Arreglos/<id>`, con link de lectura.

**Para corregir a mano:** el estado actual está en la hoja `Arreglos` (columna `estado`). La bitácora completa está en `ArreglosEventos`; no borres filas de ahí.

## 15. Cuando el admin reenvía un mes corregido (v16)

- Si llegan varios correos del mismo mes, la app se queda con el **más nuevo**. Los más antiguos quedan anotados en Procesados como "versión anterior, no usada", y sus Word se guardan en la carpeta del mes con la fecha adelante.
- Si la versión nueva llega otro día, aparece la alerta "Informe reenviado" en ese mes.
- Para volver a leer un mes que quedó mal (por ejemplo septiembre 2026): en el editor de Apps Script elige la función `reprocesarSeptiembre2026` y presiona Ejecutar. Para otro mes, `reprocesarMes('AAAA-MM')`.

## 16. Gastos que no requieren documento (v18)

En Edificio › Gastos, el comité o el admin (con su código) pueden marcar un gasto como "No requiere" cuando ya está respaldado de otra forma (sueldo de aseo, honorarios del admin).

- "Solo este mes": aplica a ese gasto puntual.
- "Siempre para {proveedor}": aplica a todos los meses de ese proveedor.
- Se guarda en la hoja nueva **Obviados** (se crea sola). Para deshacer: "Pedir documento" en la app, o borrar la fila en la hoja.
- Para activarlo: pegar Code-edificio-v18.gs en el editor, guardar e Implementar › Gestionar implementaciones › Nueva versión.

## 17. Contacto de cada persona (v19)

- La hoja **Personas** suma tres columnas al final: `telefono`, `correo` y `mostrar` (`todos` o `comite`). Se agregan solas la primera vez que corre la versión nueva.
- Cada persona los ingresa al crear su usuario, o después en Mi depto › Quiénes entran › Tu contacto. Son opcionales.
- Quién los ve: con `todos`, todo el edificio; con `comite`, solo el comité, el admin y la gente de su propio depto. Los demás ven "contacto solo para el comité".
- Para el comité y el admin, que se crean a mano en la planilla: escribe su teléfono y correo en esas columnas y pon `todos` en `mostrar`, así aparecen en "A quién recurrir".
- Ahora todos los vecinos ven nombre, depto y rol de todas las personas con usuario (nunca sus códigos).
- Para activarlo: pegar Code-edificio-v19.gs, guardar e Implementar › Gestionar implementaciones › Nueva versión.

## 18. Documentos: subir y borrar desde la app (v20)

- El comité y el admin pueden subir actas, audios y otros documentos desde Documentos (pestañas Actas u Otros). El archivo queda en la carpeta "App edificio · Documentos" del Drive y se puede ver con el link. Acepta PDF, Word, Excel, fotos, audio y video de hasta 30 MB. Un archivo más pesado se sube directo a la carpeta en Drive.
- Lo que se sube directo al Drive también aparece en la app.
- "Borrar" (hay que tocarlo dos veces) manda el archivo a la papelera de Drive. Desde ahí se puede recuperar durante 30 días. Solo funciona con archivos de Actas y de Otros.
- Cada subida y cada borrado quedan anotados en la hoja Registro.
- La fecha que muestra la app es la de creación del archivo.
- Para activarlo: pegar Code-edificio-v20.gs, guardar e Implementar › Gestionar implementaciones › Nueva versión. La primera vez Google puede pedir autorizar de nuevo el acceso a Drive.

## 19. Más rápido al guardar (v21, incluye todo lo de v20)

- Al guardar, el backend devuelve de inmediato los datos al día, así la app no tiene que hacer una segunda llamada.
- Las pestañas de la planilla se revisan una sola vez por versión del código, y no en cada llamada.
- La lista de Actas y Otros se guarda 5 minutos en memoria. Lo que se sube o se borra desde la app aparece al tiro. Lo que se sube directo al Drive puede tardar hasta 5 minutos en aparecer.
- Si borras o renombras a mano una pestaña de la planilla, ejecuta una vez la función `revisarHojas` para que el script la vuelva a crear.
- El primer uso después de un rato sigue tardando 1 a 3 segundos: es Google despertando el script.
- Carga inicial: la app guarda en el equipo lo último que vio y lo muestra al abrir mientras pide los datos nuevos ("Actualizando…" arriba). Al tocar "Salir" se borra esa copia. Además el backend lee cada hoja una sola vez por llamada.

## 20. Anuncios por correo (v22, incluye v21)

- Al publicar un anuncio en Pendientes viene marcada la casilla "Enviarlo también por correo". El correo llega a todas las personas activas que dejaron uno, en copia oculta: nadie ve los correos de los demás.
- Sale desde la cuenta dueña del script, con el nombre "Comunidad Holanda 634". En la prueba sale de tu Gmail; cuando el script pase a la cuenta del edificio, saldrá de comunidadholanda634@gmail.com.
- El asunto es "Holanda 634 · " + la primera línea del anuncio. El botón "Abrir la app del edificio" lleva a la app servida por el script (?vista=app). Si después la app vive en otra dirección (por ejemplo GitHub Pages), agrega en la hoja Config una fila con clave `urlApp` y valor el link.
- Google permite unos 100 destinatarios al día desde una cuenta Gmail normal. Para 7 deptos sobra.
- La hoja Anuncios suma la columna `correos`, con cuántas personas recibieron cada uno.
- La primera vez Google va a pedir autorizar "Enviar correo como tú". Para activarlo: pegar Code-edificio-v22.gs, guardar, Implementar › Gestionar implementaciones › Nueva versión, y aceptar el permiso.
- Quitar un anuncio: el comité o el admin abren el anuncio en la app y tocan "Quitar anuncio" dos veces. Queda en la hoja Anuncios con visible = no y anotado en Registro. El correo que ya salió no se puede recuperar.
