# Mapa de asientos PID — Add-in MyGeotab

Add-in para MyGeotab que muestra, en tiempo real, quién va sentado en cada vehículo a partir de las tarjetas RFID leídas por el lector **PID de DIDCOM** (IOX). El conductor se identifica con llave NFC (IOX-NFCREADER) y se toma de `DeviceStatusInfo`.

## Vistas
- **Flota**: tarjetas por vehículo con ocupación, conductor y alertas. Buscador por patente o nombre.
- **Detalle**: selector **Ocupación / Asientos**.
  - *Ocupación* (por defecto): un ícono por lugar con los ocupados en color, sin asignar asientos.
  - *Asientos (demo)*: plano del vehículo visto desde arriba, llenado del 1 en adelante por orden de subida. Es ilustrativo: muestra cómo se vería con sensores de peso por asiento.
  - Colores: verde = pasajero, rojo = no habilitado, naranja = sin registrar, azul = conductor.
- **Minimapa** (en el detalle): recorrido de las últimas horas, posición actual y un punto por cada subida (verde) y bajada (gris) con popup. Tocar un evento de la lista lo centra en el mapa. Leaflet + OpenStreetMap.
- **Historial**: subidas y bajadas por rango de fechas (hasta 31 días), vehículo, tipo de evento y pasajero, con fecha, hora, asiento y ubicación (posición GPS interpolada por Geotab en el instante del evento + dirección y zona). Exporta a Excel (CSV).
- **Alertas**: capacidad superada, persona no habilitada (inhabilitada, vencida o no permitida en ese vehículo) y tarjetas sin registrar. Barra en todas las vistas, aviso emergente, sonido y notificación del navegador mientras el add-in está abierto. También quedan en el Historial.
- **Personas**: todos los usuarios conductores de MyGeotab + padrón propio. Rol (conductor/pasajero; automático según el tipo de llave: personalizada = pasajero, NFC = conductor) y habilitación (estado, motivo, vencimiento, vehículos permitidos). Acciones en lote. Las llaves de conductor leídas por el PID no ocupan asiento.
- **Pasajeros (padrón)**: usuarios de Geotab con llave + padrón propio (hex de tarjeta, nombre, legajo/DNI, empresa, turno). Alta, edición, baja, importación desde Excel/CSV y lista de tarjetas leídas sin registrar.
- **Vehículos**: tipo y cantidad de asientos de pasajeros por vehículo.
- **Configuración**: descenso, desbloqueo, regla de bajada, vaciado por ignición, ventana y refresco.

## Datos
| Qué | Dónde |
|---|---|
| Lecturas de tarjetas | `CustomData` (trama `RUID` + UID). Se lee con `GetFeed`. |
| Conductor | `DeviceStatusInfo.driver` → `User` |
| Identidad del pasajero | 1) `User.keys[].serialNumber` de los conductores de Geotab (llave personalizada con el hex), 2) padrón en `AddInData` |
| Lector conectado a cada vehículo | `IoxAddOn` de tipo 4247 (IOX del PID) en el GO |
| Rol y habilitación | `AddInData` (`tipo: persona`) por usuario |
| Ubicación del historial | `LogRecord` con `fromDate = toDate` (interpolado) + `GetAddresses` |
| Ignición (opcional) | `StatusData` `DiagnosticIgnitionId` |
| Padrón, vehículos y configuración | `AddInData` con `addInId = ad6jPCvZGTvCRcGDo4yXoiQ` |

Trama de ejemplo: `52 55 49 44 | 00 00 00 8C 9A 8C 13` → `RUID` + UID `8C9A8C13` (se quitan los bytes `00` de relleno).

## Reglas de ascenso y descenso
Iguales al add-in PID:
- Relectura de la misma tarjeta antes del **desbloqueo** (60 s) → se ignora.
- Tarjeta a bordo releída antes del **descenso** (30 min) desde que subió → bajada.
- Modo *PID*: una relectura después del tiempo de descenso cuenta como nuevo ascenso (el pasajero sigue a bordo). Modo *alternar*: toda relectura es bajada.
- Al subir toma el primer asiento libre desde el 1. Si no hay lugar queda “sin asiento” y toma el primero que se libere.

## Tiempo real
El add-in consulta cada 5 s (configurable) con `GetFeed` de `CustomData`, que solo trae lo nuevo. Conductores e ignición se leen cada 30 s y los usuarios con llave cada 5 min. Con la pestaña del navegador oculta se pausa. La demora real la pone el GO al subir los datos del IOX.

## Instalación
1. GitHub Pages: *Settings → Pages → Deploy from branch → main / (root)*.
2. MyGeotab: *Administración → Sistema → Configuración del sistema → Add-Ins → Nuevo add-in*, pegar `config.json`.
3. Aparece en el menú **Actividad → Mapa de asientos**.

## Estructura
- `asientosPid.html`: página del add-in (solo referencia los archivos; MyGeotab descarta los `<style>` en línea).
- `css/asientosPid.css`: estilos según el sistema de diseño **Zenith** de Geotab (usa sus variables, con respaldo del tema claro).
- `js/logic.js`: reglas de ascenso y descenso y planos de asientos (sin DOM).
- `js/app.js`: vistas, API de MyGeotab y AddInData.

## Pruebas
```
npm install
npm test     # lógica con las tramas reales de CESETTI_TEST + interfaz con API simulada
```

# Posición WiFi — Add-in de mapa

Cuando el GO9 se queda sin señal GSM, muestra en el mapa de MyGeotab la posición que el monitor de pasajeros (ESP32) manda por WiFi a Firestore. Se instala aparte, con `configMapaWifi.json`.

- **Cuándo aparece:** la posición WiFi es más de 5 min más nueva que el último dato del GO y, además, el GO figura sin comunicación o la posición cambió más de 100 m. Cuando el GO vuelve, desaparece sola.
- **Qué dibuja:** ícono naranja con la patente en la posición WiFi (gris si tiene más de 15 min) y un círculo gris con una cruz sobre la posición vieja del GO. Un add-in no puede ocultar el ícono nativo del vehículo: la API de mapa de Geotab no lo permite.
- **De dónde lee:** `clientes/{cliente}/vehiculos`, cruzando `deviceStatusInfo.device.serialNumber` con la serie del GO. La hora es `posicion.fecha`; `deviceStatusInfo.dateTime` es la de escritura.
- **Qué vehículos:** solo los que el usuario puede ver en MyGeotab y pasan el filtro del mapa. Solo se consultan en Firestore los que tienen el GO atrasado.

## Acceso a Firestore
El add-in entra con una cuenta de Firebase Authentication propia, que solo puede leer. Sus datos se cargan en *Configurar* y quedan en `AddInData` de la base, no en este repositorio. Cualquier usuario de esa base podría recuperarlos, así que va una cuenta por cliente, limitada a ese cliente.

El mismo add-in sirve para todos los clientes: cada base de MyGeotab guarda su propia configuración. Para sumar un cliente:
1. Crear su cuenta de lectura en Firebase Authentication.
2. Crear en Firestore el documento `lectores/{UID de la cuenta}` con el campo `cliente` (texto), igual al nombre del documento en `clientes`.
3. Instalar el add-in en la base del cliente y cargar esos datos en *Configurar*.

La regla se publica una sola vez, dentro del bloque de `vehiculos` en `firestore.rules`:

```
allow read: if request.auth != null
  && get(/databases/$(database)/documents/lectores/$(request.auth.uid)).data.cliente == cliente;
```

`lectores` no debe tener ninguna regla que permita escribir desde afuera: se carga desde la consola.
