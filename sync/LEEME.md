# Sincronizar la planilla con el documento de planificación

El sitio lee la planilla «Caminantes San Rafael 2027 – Actividades». Este script hace que la planilla se actualice sola cuando cambia el documento «CAMINANTES - PLANIFICACIÓN SAN RAFAEL.docx»: lo revisa cada 15 minutos y, si cambió, pasa a la planilla las fichas, el cronograma (día y hora) y el menú.

## Instalación (una sola vez, unos 5 minutos)

1. Abrí la planilla y andá a **Extensiones → Apps Script**.
2. Borrá lo que haya en `Código.gs` y pegá todo el contenido de `SincronizarPlanificacion.gs`. Guardá (ícono del disquete).
3. A la izquierda, en **Servicios**, tocá **+**, elegí **Drive API** (versión v3) y tocá **Agregar**.
4. Arriba, elegí la función **instalar** y tocá **Ejecutar**. Google te va a pedir permisos: aceptá con tu cuenta.
5. Listo. En **Registro de ejecución** vas a ver qué actividades se actualizaron o agregaron.

Para forzar una actualización sin esperar los 15 minutos, ejecutá **sincronizarAhora**.

## Qué hace y qué no

- Toma como fuente el documento: si una ficha cambia ahí, se actualiza en la planilla.
- Reconoce cada actividad por su nombre, aunque esté escrito un poco distinto. También usa los nombres que figuran como «…» en la columna Notas.
- Agrega a la planilla las fichas nuevas que tengan objetivos o desarrollo. Si no las encuentra en el cronograma, quedan con día «A confirmar».
- No borra filas y no pisa datos de la planilla con celdas vacías del documento. Las columnas Tipo y Notas no las toca.
- La copia de respaldo dentro de `index.html` no se actualiza sola: solo se usa si la planilla no se puede leer.
