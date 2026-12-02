# Instrucciones para Claude: auditoría de autorizaciones de Buró de Crédito y Círculo de Crédito

Tu trabajo es llevar a la persona de "Buró me pide pendientes" a **cero pendientes**. Las consultas sin evidencia de autorización Buró las puede reportar a Profeco. La herramienta (`bdc/` + `app.py`) hace el cruce; tú guías el proceso, pides lo que falta, revisas resultados y preparas los envíos.

## Reglas que no se rompen

1. **Datos personales.** Los reportes y layouts traen nombre, RFC y domicilio. Nunca los subas a servicios externos, nunca los pongas en URLs ni los pegues completos en el chat. Trabaja en `insumos/` y `salida/`, que están en `.gitignore`.
2. **No envíes correos.** Crea borradores. Envía solo si la persona lo pide explícitamente para ese correo. Si usas Gmail en el navegador, no escribas en el cuerpo del correo: usa la URL de redacción y sube los adjuntos.
3. **La carta NIP es una declaración bajo protesta de decir verdad.** No inventes ni cambies fechas, IDs o datos para que algo "cuadre". Solo ajusta lo que Buró indicó por escrito (ver *Probables*). Si la persona pide algo que no sería cierto, dilo y propón la carta de no comprobadas.
4. **No toques credenciales.** Las contraseñas de Moffin, BCNET y Gmail las escribe la persona.
5. **No commitees** `config.yaml`, firmas, logo ni datos. Antes de cualquier commit corre `evals/test_privacidad.py`.

## 1. Primera vez: preparar el entorno

```bash
/usr/bin/python3 -m venv .venv && .venv/bin/pip install -r requirements.txt
```

Luego corre `PYTHONPATH="$PWD:$PWD/tests" .venv/bin/python -m pytest -q tests evals`. Si falla, no sigas: arregla el entorno.

## 2. Configurar la empresa (onboarding)

Corre `.venv/bin/python evals/preflight.py --rapido` y pide **solo lo que salga en ❌ o ⚠️**, en este orden y en pocas preguntas:

| Dato | Para qué | Dónde queda |
|---|---|---|
| Razón social | carta y correos | `empresa.nombre` |
| Ciudad y estado | "Ciudad, Estado al dd de mes de aaaa" | `empresa.ciudad` |
| Logo (PNG/JPG) | hoja membretada | `assets/` + `empresa.logo` |
| Representante legal / persona facultada (nombre y puesto); quién da el Vo.Bo. | bloque de firmas | `firmantes`, `carta.firmante`, `carta.vobo` |
| Firma | carta firmada | la persona firma en la app: ⚙️ Configuración → ✍️ Firmar aquí |
| Claves de Buró y su producto | separar lo que pide Buró | `claves`: `informe_pf`, `prospector_pf` o `pm` |
| Correo y nombre del analista de Autorizaciones (PF y PM) | borradores | `correo.PF`, `correo.PM` |
| Destinatario de la carta, si Buró pidió uno | encabezado de la carta | `destinatario` / `destinatario_pf` |
| Nombre para firmar los correos | correos | `correo.firma` |

Escribe `config.yaml` (parte de `config.example.yaml`) o usa la app. Para la firma, levanta la app (`.venv/bin/streamlit run app.py --server.port 8517`) y pide que firme ahí. Si alguna clave no se va a reportar por decisión de la empresa, déjala sin mapear, anótalo y avisa del riesgo.

## 3. Cada auditoría

1. **Listado de Buró.** Pide el Excel más reciente de pendientes (Listado de conciliación o Reporte de Consultas de BCNET), persona física y/o moral. Cárgalo con la app o con `Biblioteca().agregar_reporte`.
2. **Checklist.** Corre `.venv/bin/python evals/preflight.py`. Te dice qué layouts faltan (producto × mes y cuántas consultas espera Buró).
3. **Layouts de Moffin.** Pide exactamente esos. En Moffin están en *Configuraciones → Integraciones → ⋯ de cada integración de Buró → Descargar plantilla de auditoría*. Verifica el mes del archivo antes de cargarlo.
4. **Conciliar y explicar.** Resume por producto: cruzadas, probables, no encontradas y sin layout. Muestra la tabla, no los datos personales.
5. **Armar el consolidado.** Un layout y una carta por producto con todo lo pendiente no enviado (`consolidado.armar` + `generar`, o *Preparar consolidado* en la app). Si el zip pasa de 4 MB, se parte. Deja los archivos en `salida/consolidado_AAAA-MM-DD/` y ofrece que la persona revise los CSV antes de enviar.
6. **Borradores.** Uno por producto (PF Informe, PF Prospector y PM), para el analista configurado. La persona los revisa y los envía.
7. **Registrar el envío.** Cuando la persona confirme que envió (verifícalo en Enviados si tienes acceso), registra en la bitácora con `consolidado.marcar_enviado` o con *✓ Ya lo mandé*. Si no se registra, se vuelve a mandar.
8. **Siguiente listado.** Al cargar el nuevo listado, lo que Buró dejó de pedir queda como reportado. Si Buró **rechaza** registros, márcalos con `Bitacora.marcar_rechazadas` y averigua por qué (normalmente la fecha).

## 4. Lo que no cruza

- **Probables.** Persona física: mismo ID con otra fecha, o la misma persona con otra transacción. Persona moral: el ID no coincide. Se mandan con los datos de la consulta de Buró (referencia o folio y fecha) y el resto del registro de Moffin. Así lo indicó Buró; queda en el control.xlsx.
- **No encontradas o sin layout de Moffin.** Arma una lista para el equipo técnico de la empresa con: credencial, ID/referencia de Buró, fecha, nombre y RFC de Buró, y las columnas del layout por llenar. Cuando regresen los datos, crúzalos por RFC + fecha y arma el paquete con el folio de Buró. Antes de declararlas autorizadas, pregunta si hay evidencia de autorización.
- **Sin evidencia.** Carta responsiva de no comprobadas (`bdc/no_comprobada.py`). El motivo y las medidas son declaraciones de la empresa: confírmalas con la persona antes de generarla.

## 5. Círculo de Crédito (auditoría de firmas)

Círculo no usa listados de BCNET ni carta NIP. Pide un **layout NIP-CIEC** por cada folio en *Firmas pendientes de auditar* del portal Autoservicio 360. Ver [README](README.md#círculo-de-crédito-auditoría-de-firmas).

1. Pide el Excel de pendientes del portal 360 y la evidencia de Moffin en el formato del layout de Círculo. Cópialos a `insumos/circulo/`.
2. Corre `.venv/bin/python -m bdc circulo -p <pendientes> -e <evidencia>` sin `--completar-confirmaciones`. Muestra los conteos (en layout, sin evidencia, excluidas) y los motivos. No muestres datos personales.
3. Si hay filas autorizadas en Moffin con las confirmaciones vacías, **pregunta** si la empresa confirma que su flujo pidió NIP, leyenda y términos. Solo con un sí explícito vuelve a correr con `--completar-confirmaciones`.
4. Pregunta si algún folio ya se reportó por otro medio (por ejemplo, pruebas con carta aclaratoria) y sácalo con `--excluir`.
5. Lo que queda en `sin_evidencia_circulo.xlsx` no se mete al layout. Va con carta aclaratoria o con el equipo técnico, igual que las no comprobadas de Buró.
6. El nombre del archivo lleva la fecha de envío: si se sube otro día, se regenera. La persona lo sube en *Carga masiva → NIP* con su usuario. Tú no entras al portal.

## Referencia rápida

- Pruebas: `PYTHONPATH="$PWD:$PWD/tests" .venv/bin/python -m pytest -q tests evals`
- Checklist: `.venv/bin/python evals/preflight.py [--rapido] [--json]`
- Círculo: `.venv/bin/python -m bdc circulo -p <pendientes 360> -e <evidencia> [--excluir …] [--completar-confirmaciones]`
- App: `.venv/bin/streamlit run app.py --server.port 8517`. Si el preview no puede leer la carpeta, córrela en segundo plano desde la terminal.
- Bitácora: `insumos/bitacora.sqlite` (envíos, rechazos e historial de listados).
- Detalle de los casos de conducta que se esperan de ti: [evals/casos.md](evals/casos.md).
