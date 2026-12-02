# Conciliador de autorizaciones de Buró de Crédito y Círculo de Crédito

Buró de Crédito pide periódicamente la **evidencia de autorización (NIP)** de cada consulta que hiciste. Si no la entregas, la consulta queda como *no comprobada* y Buró puede reportarla a Profeco. Esta herramienta cruza el **listado de pendientes de Buró** con los **layouts de auditoría de Moffin** y arma lo que pide Buró, por producto:

- **Layout consolidado** (.csv dentro de un .zip) con solo las consultas que Buró pidió, en el formato de Moffin.
- **Carta NIP** (PDF y Word) membretada y firmada, con la lista de folios.
- **Excel de control** con lo que se ajustó y lo que no se pudo cruzar.
- **Borrador en Gmail** para el analista de Autorizaciones de Buró (opcional).

> **Privacidad:** los archivos traen nombre, RFC y domicilio de tus clientes. Todo corre en tu computadora. `insumos/`, `salida/`, `config.yaml`, el logo, las firmas y cualquier Excel, CSV, PDF o Word están en `.gitignore`: no los subas a ningún lado.

## Cómo se usa: con Claude Code

1. Descarga (clona) este repositorio y ábrelo en **Claude Code**.
2. Escribe: *"Quiero empezar una auditoría de Buró"*. Claude sigue [CLAUDE.md](CLAUDE.md):
   - instala lo necesario;
   - te pide los datos de tu empresa (razón social, ciudad, logo, quién firma, tus claves de Buró, correos de tus analistas en Buró) y te ayuda a dibujar la firma en la app;
   - te pide el **listado de pendientes de Buró** y te dice **qué layouts descargar de Moffin** (producto y mes);
   - concilia, te explica qué quedó y arma los paquetes para que los revises;
   - crea los borradores de correo. **Nunca envía nada sin tu autorización.**
3. Cuando mandes los correos, avísale para registrar el envío. El siguiente listado de Buró mostrará qué se dio de baja.

Antes de conciliar, Claude corre la checklist de [`evals/`](evals/README.md) para confirmar que no falta nada.

## Uso con la app (sin Claude)

```bash
/usr/bin/python3 -m venv .venv
```

```bash
.venv/bin/pip install -r requirements.txt
```

```bash
.venv/bin/streamlit run app.py
```

1. **⚙️ Configuración** (barra lateral): empresa, ciudad, logo, destinatario de la carta, personas facultadas con su firma (**✍️ Firmar aquí** con mouse o trackpad), correos de Buró y **claves de Buró → producto**. Se guarda en `config.yaml`.
2. **📥 Cargar solicitud de Buró:** el *Listado de conciliación* de BCNET (persona física y/o moral) o el *Reporte de Consultas*. Cada listado nuevo reemplaza al anterior: **lo que Buró deja de pedir queda como reportado**.
3. **📥 Cargar layouts de Moffin:** en Moffin, *Configuraciones → Integraciones → ⋯* de cada integración de Buró → **Descargar plantilla de auditoría**, un archivo por mes. Se pueden subir varios o un .zip.
4. **Consolidado por mandar:** *Preparar consolidado* genera el ZIP, la carta y el control; **📝 Crear borrador en Gmail** (opcional); al enviarlo, **✓ Ya lo mandé**.
5. **Calendario** por producto (año × mes) y **Detalle de lo que falta**: layouts por descargar y consultas que no se encontraron.

## Reglas de cruce

| Entidad | Buró | Layout Moffin |
|---|---|---|
| Persona física (Informe y Prospector) | `Referencia` | `No. transaccion` (exacto) y **misma fecha** (Buró rechaza ±1 día) |
| Persona moral | `Id Consulta` | `No. transaccion` como número (sin ceros a la izquierda), ±1 día |

- **Probables** (mismo ID con otra fecha, o la misma persona con otra transacción): se mandan con los datos de la consulta de Buró (referencia/folio y fecha) y el resto del registro de Moffin, como lo indica Buró.
- **No encontradas:** pide a tu equipo técnico buscarlas; si no hay evidencia, se reportan con la *carta responsiva de no comprobadas* (en *Detalle de lo que falta*).
- Un correo no debe pasar de ~4 MB de layout: si pasa, se parte en varios correos con la misma carta.

## Círculo de Crédito (auditoría de firmas)

Círculo pide la evidencia del 100% de las consultas que aparecen como *Firmas pendientes de auditar* en su portal **Autoservicio 360**. Para las consultas autorizadas por NIP, la evidencia es un **layout NIP-CIEC** de 16 columnas.

1. En el portal 360, en *Firmas pendientes de auditar*, descarga el Excel de pendientes. Su nombre empieza con tu número de otorgante.
2. Consigue la **evidencia de Moffin** con las columnas del layout de Círculo (`FOLIO_CDC` … `ACEPTACION_TERMINOS_Y_CONDICIONES`), en .csv o .xlsx. Si trae `ESTATUS_MOFFIN`, `NO_ENCONTRADA` quiere decir que no hay autorización.
3. Arma el layout:

```bash
.venv/bin/python -m bdc circulo -p "000000_Reporte_Consultas_Firmas_Pendientes_De_Auditar.xlsx" -e evidencia.csv
```

Así se arma el layout:

- El folio, el nombre, el RFC, el usuario y la fecha y hora de consulta salen del reporte de Círculo, porque tienen que coincidir con lo que Círculo registró. La fecha y hora de aprobación, el domicilio y las confirmaciones salen de Moffin.
- Solo entra lo que tiene evidencia y aprobación anterior o igual a la consulta. Lo demás queda en `sin_evidencia_circulo.xlsx`, para el equipo técnico o para una carta aclaratoria.
- `--completar-confirmaciones` pone `SI` en las confirmaciones que vengan vacías en filas autorizadas en Moffin. Úsalo solo si la empresa confirma que su flujo siempre pide NIP, leyenda y términos.
- `--excluir FOLIO …` saca folios que ya se reportaron por otro medio.
- El archivo se llama `OOOOOOAAMMDDPF01.xlsx`: otorgante, fecha de envío, PF o PM y número de entrega del día (`--entrega 2` para la segunda). Si lo subes otro día, vuelve a generarlo.
- Se sube en el portal 360, en *Carga masiva → NIP*. Círculo lo valida en un máximo de 72 horas hábiles. Las rechazadas aparecen con su motivo en *Firmas rechazadas*.

## Conectar Gmail (opcional)

Los borradores se crean con la API de Gmail usando solo el permiso para crear borradores (`gmail.compose`); la app nunca envía correos.

1. En [Google Cloud Console](https://console.cloud.google.com/) (proyecto de tu empresa): *APIs y servicios* → habilita **Gmail API**.
2. *Pantalla de consentimiento OAuth*: tipo **Interno**.
3. *Credenciales* → **ID de cliente OAuth** → tipo **App de escritorio** → descarga el JSON.
4. En la app: **⚙️ Configuración → Correo a Buró** → sube el JSON. Se guarda en `.secrets/` (no se sube al repo).

## Línea de comandos

Buró:

```bash
.venv/bin/python -m bdc cobertura -p "Listado PF.xlsx" "Listado PM.xlsx" -l layouts/
```

```bash
.venv/bin/python evals/preflight.py
```

## Pruebas

```bash
PYTHONPATH="$PWD:$PWD/tests" .venv/bin/python -m pytest -q tests evals
```

Las pruebas usan solo datos ficticios (`tests/config_prueba.yaml`).
