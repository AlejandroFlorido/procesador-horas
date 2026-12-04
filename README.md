# Procesador de Horas

Procesa el archivo que exporta el reloj de fichadas, calcula las horas de cada turno y el total semanal por empleado, y detecta errores de marcación. Devuelve un Excel listo para liquidar.

**Versión web:** https://alejandroflorido.github.io/procesador-horas/

## Menú

- **Bares** → liquidar horas.
- **BRIE** → flujo en 3 pasos: **Liquidar → Adelantos → Mercadería**. Desde Liquidar, el botón "Siguiente paso" lleva el archivo ya procesado a Adelantos, y de ahí a Mercadería.
  - **Liquidar:** además del archivo, se completa el **sueldo por hora** (igual para todos). Calcula el sueldo de cada empleado con sus horas totales y lo agrega al Excel (hoja Resumen).
  - **Adelantos:** se elige el empleado en un desplegable, se escribe el monto y se resta. El empleado queda en verde para no restarlo dos veces ("Deshacer" por si hubo un error). Con "Continuar" se pasa a Mercadería; no hace falta que todos tengan adelanto. Si el adelanto **supera el sueldo**, se permite pero avisa y el empleado queda **en amarillo** (a cobrar negativo).
  - **Mercadería:** se carga **una sola vez** el Excel "Merc. a Personal" (sirve tal como sale del sistema, usando el SubTotal, o con los descuentos ya cargados, usando el SubTotal c/Desc.; las columnas se ubican por su título) y queda guardado en el navegador para todas las sucursales. Si el reporte viene tal como sale del sistema, se aplica solo el **25% de descuento según rubro** (sin descuento: bebidas, cigarrillos/vapers/encendedores, producción propia BRIE salvo ensaladas, verdulería y carnicería La Esperanza; Nani, ensaladas y huevos sí llevan). Cada cuenta tiene un **detalle por producto** donde se puede tildar o destildar el descuento; la corrección se recuerda para ese producto. Si el archivo ya trae *SubTotal c/Desc.*, se usa tal cual. Por cada empleado del local se sugiere su cuenta por coincidencia de nombre (★); al restarla queda en verde, o en amarillo si adelanto + mercadería supera el sueldo (se permite). Cada cuenta se aplica una sola vez en total; "Deshacer" y "Liberar" corrigen errores. Al final, **Descargar liquidación final** genera el Excel con Sueldo, Adelanto, Mercadería y A cobrar.

## Qué hace la liquidación

- Lee el reporte del reloj en el **formato nuevo** (CSV con columnas Nombre, Apellido, ID, Departamento, Fecha, Tiempo; la fila de títulos puede estar en cualquier lugar o faltar). Si el archivo trae **varios departamentos** (ej. Chale, Patagonia y Policastro), al cargarlo se elige de cuál son las horas y el resto se ignora y también el formato viejo de una sola columna. Ignora los encabezados del reporte.
- Empareja entrada y salida usando **fecha + hora**, así que los turnos que pasan la medianoche (ej. 19:00 → 02:00) se calculan bien.
- Escribe las horas de cada turno y el **total semanal** (formato `[h]:mm:ss`).
- Antes de procesar pide el **nombre del bar**; el Excel se descarga con ese nombre.
- Encierra a cada empleado en un cuadro y agrega una hoja **Resumen**.
- Marca con colores:
  - **Turno extendido**: más de 8 h + 1:30 de tolerancia (desde 9:30 h).
  - **Turno sospechoso**: más de 12 h (probable marca faltante).
  - **Turno muy corto**: menos de 30 min.
  - **Marca sin pareja**: falta la entrada o la salida (no suma horas).
  - **Marca repetida**: dentro de 10 min de la anterior; se ignora.

Los límites se ajustan al principio de `lectorExcel_IA.py`.

## Privacidad

La versión web corre Python dentro del navegador ([Pyodide](https://pyodide.org)). El archivo **no se sube a ningún servidor** y no se guarda nada: se procesa en la compu del usuario y se descarga el resultado.

## Archivos

| Archivo | Para qué |
|---|---|
| `lectorExcel_IA.py` | Lógica de procesamiento + versión de escritorio (Tkinter) |
| `web.py` | Puente entre la página y la lógica |
| `index.html` | Interfaz web |

## Versión de escritorio

```bash
pip install -r requirements.txt
python lectorExcel_IA.py
```

## Cómo activar Adelantos o Mercadería

Las dos secciones de BRIE ya tienen su lugar preparado:

1. **Lógica:** completar `adelantos.py` o `mercaderia.py` (funciones `procesar` y `exportar_excel`). La liquidación del paso 1 está disponible con `liquidacion()`. En la página, cada paso lee y guarda sus resultados en el objeto `flujo` (`flujo.liquidacion`, `flujo.adelantos`, `flujo.mercaderia`).
2. **Pantalla:** en `index.html`, armar el contenido dentro de `<div id="contenido-adelantos">` o `<div id="contenido-mercaderia">`.
3. **Activar:** en `index.html`, en `SECCIONES_BRIE`, cambiar `ACTIVA: false` por `ACTIVA: true`. Con eso se quita el cartel "Próximamente" del menú y se muestra el contenido.
