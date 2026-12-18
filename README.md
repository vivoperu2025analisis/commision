# Calculadora de target: promotores y supervisores

Una página web estática que lee el Excel mensual de target, aplica las reglas de supervisor y genera las líneas SQL para cargar a la base. Todo corre en el navegador y el Excel no se envía a ningún servidor.

## Uso

1. Abre `index.html`. Puedes publicarlo en GitHub Pages o servirlo en local con `python -m http.server`.
2. Pulsa **Subir Excel** y elige el archivo con las pestañas `tg`, `m_pos`, `super`, `cv_first` y `h_cv`.
3. Navega por las pestañas **Supervisores**, **Promotores** (con filtro de días trabajados), **Detalle por ruta**, **Alertas** y **SQL**.
4. Copia o descarga el SQL de promotores y el de supervisores.

## Pestañas y llaves

| Pestaña | Para qué se usa |
|---|---|
| `tg` | **Fuente de verdad** (Excel limpio de FFVV): supervisor, zona, Account_vv, pos, DNI, fechas y Target final. Si otra pestaña dice algo distinto, gana `tg`. |
| `m_pos` | `Account_vv & pos` → `id_vv` (también prueba con `pos_vv`) |
| `super` | Supervisor → `id_ur` (id_sup_tg) e `id_lv` |
| `cv_first` | Plan inicial: cuántas coberturas tiene cada POS. Es el tope; nunca se cuenta más. |
| `excluir` | (Opcional) POS que no cuentan para el supervisor. Ver abajo. |
| `h_cv` | Solo datos del promotor: `id_ur`, `id_ty`, `id_ps`, `id_lv` del **último día que el promotor aparece** en `h_cv`. También sirve para deducir `zona → id_zn` y para validar contra `tg`. |

El DNI se trata siempre como texto de 8 dígitos, completando con ceros a la izquierda (5054816 → 05054816).

## Reglas

**Promotor.** Se suma el `Target final` por `(id_ur, id_vv, id_ty, id_ps, id_lv)`. Se excluyen las filas con DNI vacío, nulo o cero.

**Supervisor.** Una ruta es `supervisor + id_vv`.

1. **Coberturas que cuentan:** cuántos están activos el último día del mes (FECHA_FIN = fin de mes en `tg`): promotores distintos **más** los cupos OPEN / SUPERVISOR sin DNI. Como mínimo 1 y como máximo lo que diga `cv_first`. Ejemplo: Tf_Chorrillos con plan 2, un promotor (60) y un OPEN (20) activos al 30 → cuentan los dos (80).
2. **Target 0:** si en la ruta hay quien tiene target 0 y quien tiene target mayor a 0, siempre cuenta el que tiene target. Esto va antes que las demás reglas.
3. **Con 1 cobertura:**
   - gana el promotor que estuvo más días;
   - si empatan, el más cercano a fin de mes;
   - si sigue el empate, el de mayor target.
4. **Con doble cobertura:** primero cuentan los activos el último día del mes; después se aplica la misma regla.
5. Si el promotor elegido estuvo **16 días o menos en la cobertura**, su target se multiplica por 0.5 y se redondea hacia arriba. Los días en la cobertura van de su **primera fecha de inicio a su última fecha fin en `tg`**, sumando todos sus POS: si entró el 01 y su último día fue el 21, son 21 días aunque en un POS estuvo 4, en otro 10 y en otro 7. Con 21 días no se divide ninguno de sus puntos. Se puede cambiar a "menos de 16", el número de días, el factor y el redondeo.
7. El target siempre sale de `Target final` de `tg`, también para los POS que no están en `cv_first`. `h_cv` no se usa para el target.
6. Por defecto, las rutas sin promotor (OPEN / SUPERVISOR) suman al supervisor sin la regla de días. Las dos cosas se pueden cambiar.

Días = `FECHA_FIN − FECHA_INICIO + 1` (de `tg`).

## Exclusiones manuales (POS que no cuentan para el supervisor)

El POS excluido no suma al supervisor. El promotor **sí** sigue cobrando su target. Hay tres formas de excluir y se pueden combinar:

1. **Pestaña `excluir` en el Excel** (recomendado, porque queda guardado con el archivo del mes):

   | Supervisor | pos | Motivo |
   |---|---|---|
   | Frank Paiva | Tf_Piureal | Acordado con FFVV |
   | | Cac Ayacucho | Fuera de meta este mes |

   - La columna `pos` (o `POS_vv`) o la columna `id_vv` es obligatoria.
   - `Supervisor`, `Account_vv` y `Motivo` son opcionales.
   - Si dejas vacío el supervisor, se excluye el POS para todos.
2. **Caja de texto en la página:** una línea por POS, con el formato `Supervisor | POS`, solo el POS o su `id_vv`. Se guarda solo en tu navegador.
3. **Botón Excluir** en la pestaña **Detalle por ruta**: escribe la línea en la caja por ti.

Las exclusiones aplicadas y las que no encontraron el POS aparecen en **Alertas**.

## Alertas

- Promotor con más de un supervisor en el mes (supervisores en orden de fechas)
- Supervisor con más de una zona, o zona con más de un supervisor (en `tg`)
- `cv_first` con Account_vv que no cruza; se intenta con Account_int y luego con el nombre del POS
- Más cobertura que el plan inicial (más promotores activos a fin de mes que en `cv_first`)
- POS que no está en `cv_first` (se toma cobertura 1)
- Supervisor distinto entre `tg` y `h_cv` (gana `tg`)
- DNI sin datos en `h_cv`, DNI que no tiene 8 dígitos
- POS sin `id_vv`, zona sin `id_zn`, supervisor sin `id_ur` o sin `id_lv`, filas duplicadas

## Formato SQL

```
-- promotores: (fecha, id_ur, id_vv, id_ty, id_ps, id_lv, target)
('2026-11-30',1596,4427,3,1,2,0),
-- supervisores: (fecha, id_sup_tg, id_zn, id_vv, 'Account_int', tg_sup, id_lv)
('2026-11-30',1569,7,2951,'RETAIL',5,2),
```

La fecha por defecto es el último `FECHA_FIN` de `tg` (fin de mes) y se puede cambiar. Si escribes el encabezado `INSERT INTO ... VALUES`, la sentencia sale completa y termina en `;`.

## Estructura

```
index.html     interfaz
js/calc.js     lógica pura (sin DOM; en Node: require('./js/calc.js'))
js/app.js      eventos, lectura del Excel (SheetJS) y renderizado
data/          opcional: preload.json con datos precargados (no subir al repo)
```

## Datos personales

El Excel tiene DNI y nombres. No subas `.xlsx` ni `data/preload.json` al repositorio; el `.gitignore` ya los excluye.
