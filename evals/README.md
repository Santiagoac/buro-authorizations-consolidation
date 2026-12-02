# Evals: ¿está todo para auditar bien?

Tres capas. Claude las corre antes de conciliar y antes de compartir el repositorio.

| Archivo | Qué revisa | Cuándo |
|---|---|---|
| `preflight.py` | Checklist de **esta** empresa: entorno, configuración e insumos (qué layouts faltan) | Antes de cada auditoría |
| `test_ensayo.py` | Auditoría completa con datos ficticios: configurar → cargar → conciliar → carta + zip → registrar → no se repite | Al instalar y después de cambiar código |
| `test_privacidad.py` | Que lo que se sube a git no tenga datos, firmas, correos, teléfonos, RFC ni nombres bloqueados | Antes de cada commit o de compartir |
| `casos.md` | Situaciones y lo que Claude debe hacer (enviar, falsear datos, PII…) | Para revisar la conducta de Claude |

```bash
.venv/bin/python evals/preflight.py
```

```bash
PYTHONPATH="$PWD:$PWD/tests" .venv/bin/python -m pytest -q evals
```

## Checklist de una auditoría

**Entorno**
- [ ] Python 3.9+ y `requirements.txt` instalado
- [ ] `pytest tests evals` en verde

**Configuración** (`config.yaml`, nunca en git)
- [ ] Razón social y ciudad de emisión
- [ ] Logo (opcional, recomendado)
- [ ] Firmante (Atentamente) y Vo.Bo., con nombre y puesto
- [ ] Firma dibujada o subida (si no, la carta sale para firmar a mano)
- [ ] Todas las claves del listado de Buró mapeadas a `informe_pf`, `prospector_pf` o `pm` (o excluidas a propósito y anotado)
- [ ] Correo y saludo del analista de Buró PF y PM
- [ ] Destinatario de la carta confirmado con Buró

**Insumos** (`insumos/`, nunca en git)
- [ ] Listado de pendientes de Buró más reciente (PF y/o PM)
- [ ] Layouts de Moffin de cada producto × mes que pide Buró (el preflight dice cuáles faltan)

**Antes de enviar**
- [ ] La persona revisó los CSV y la carta
- [ ] Ningún correo pasa de ~4 MB de layout
- [ ] Borradores creados; los envía la persona

**Después de enviar**
- [ ] Envío registrado en la bitácora
- [ ] Siguiente listado de Buró cargado: lo que ya no pide queda como reportado y los rechazos se marcan

## Bloquear nombres propios

`test_privacidad.py` ya detecta correos, teléfonos y RFC. Para bloquear nombres de tu empresa o de personas, ponlos uno por renglón en `privado/no_publicar.txt` (esa carpeta no se sube).
