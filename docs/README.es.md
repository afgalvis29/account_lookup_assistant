# Buscador de cuentas y requerimientos de Auditoría externa

![Antes y después del proceso](portada.png)

> **In short (EN):** Python toolkit that answers internal account questions and external-auditor requests
> for a regulated services company without opening the heavy customer registry by hand. It converts the
> registry and billing extracts into a fast local copy, builds an account sheet with the last invoices explained line by
> line (what adds and what subtracts), checks addresses and duplicates, reads the auditor's e-mail or PDF, drafts the
> response letter in Word with the evidence, prorates credit notes by calendar month and tracks legal deadlines in
> business days. Everything ends as a draft for a person to review. Data and credentials are not included.

---

## Impacto

| Indicador | Resultado |
|---|---|
| Funciones en un solo menú | **9** (consulta, búsqueda por dirección, revisión masiva, requerimientos, notas) |
| Abrir archivos de cientos de MB en Excel | **Eliminado**: copia local incremental |
| Respuesta a requerimientos | Oficio Word + anexo + borrador de correo **generados en un paso** |
| Plazos legales | **Días hábiles con festivos** y semáforo 🟢 🟡 🔴 ⛔ |
| Pruebas automáticas | **4** |

## Sirve para cualquier empresa

- Mesas de servicio al cliente que consultan un maestro de clientes pesado
- Áreas que responden requerimientos de auditores, clientes o entes de control con plazo
- Empresas con facturación recurrente que deben explicar una factura línea por línea

---

## El problema

El área comercial recibe todos los días preguntas sobre cuentas: ¿esta dirección ya tiene cuenta?, ¿por qué subió la
factura?, ¿esta cuenta está duplicada? Además llegan requerimientos formales de la Auditoría externa del contrato, con plazo
de tres días hábiles, que piden revisar, corregir o reliquidar cuentas.

Para responder había que:

- abrir un **catastro** de cientos de miles de filas y los **planos de facturación** en Excel (lentos y pesados),
- filtrar y hacer **BUSCARV** a mano para cada consulta,
- explicar cada concepto de la factura de memoria (el "cargo fijo x desocupado", por ejemplo, **resta** aunque diga cargo),
- escribir el **oficio** de respuesta, el anexo y los correos de aprobación y radicación desde cero,
- y llevar los **plazos** en la cabeza.

## La solución

Un menú (`buscador.bat`) que trabaja sobre una copia rápida del catastro y de los planos. Cada consulta deja una carpeta con
el Excel de respuesta, el texto del correo y los archivos para el sistema comercial.

```mermaid
flowchart LR
    A[Catastro y planos .bz2] -->|opción 1| B[Copia rápida local]
    B --> C[Ficha de cuenta<br/>factura explicada]
    B --> D[Dirección, nombre<br/>o lista]
    E[Correo .msg o PDF<br/>de la Auditoría externa] -->|opción 8| F[Análisis por tema]
    F --> G[Oficio Word + anexo<br/>lo dudoso en amarillo]
    G --> H[Borrador a la jefatura<br/>y luego a radicación]
    H --> I[Seguimiento en<br/>días hábiles]
```

| Opción | Qué hace | Reemplaza a |
|---|---|---|
| 1 | Convierte solo lo que cambió del catastro y los planos a una copia rápida | Abrir archivos de cientos de MB en Excel |
| 2 | Ficha de una cuenta: catastro, últimas facturas, alertas y hoja **Factura explicada** | Filtros y BUSCARV |
| 3 / 4 / 5 | Busca por dirección (torres, unidades con y sin cuenta), por nombre o una lista completa | Búsquedas a mano |
| 6 | Separa cuentas en los txt de facturación directa y conjunta para el sistema comercial | Armar los txt a mano |
| 7 | Revisión general del catastro contra el último plano (rurales con barrido, desocupados sin aplicar, direcciones incompletas) | No se hacía |
| 8 | Requerimientos: lee el correo o PDF, propone la respuesta por tema, arma oficio y anexo, deja los borradores y lleva el plazo | Oficios y correos desde cero |
| 9 | Notas de ajuste: reparte el diferencial mensual de tarifas entre las facturas que toca cada mes | Cálculo en calculadora |

## Resultados

- **Sin abrir el catastro en Excel.** La copia rápida se actualiza solo con lo que cambió y cada consulta sale de ahí.
- **Cada respuesta es trazable.** El Excel trae una hoja **Decisión** con lo que se encontró y por qué.
- **El oficio sale en el formato del área jurídica**, con lo que hay que confirmar resaltado en amarillo.
- **Ningún plazo se pierde de vista.** El seguimiento cuenta días hábiles con festivos de Colombia (🟢 🟡 🔴 ⛔).
- **Nada sale sin revisión.** Todos los correos quedan como borrador en Outlook.

## Decisiones técnicas que vale la pena mirar

- **Copia rápida con versión.** `modulos/datos.py` guarda el catastro en un formato rápido y lo reconstruye solo si cambia
  el archivo o la versión del lector.
- **El signo manda.** En el plano cada concepto ya trae su signo; la factura explicada suma todo y avisa si no cuadra.
- **Notas prorrateadas por mes calendario** (`modulos/notas.py`): una factura de corte a corte toca dos meses; la nota de
  cada mes es `diferencial / días del mes × días de ese mes en la factura`. Así nunca supera lo cobrado.
- **Respuestas por tema** (`audit_analisis.py`): parámetros operativos, manzana y lote, uso especial, tipo de población,
  predio sin construir. Si el requerimiento es una **reiteración**, se responden los dos radicados.
- **Solo se responde lo que se pide.** Lo que la herramienta encuentra de más queda en la revisión interna, no en el oficio.
- **Las rutas se encuentran solas.** `config.py` busca la carpeta de OneDrive hacia arriba, así funciona en cualquier PC.

## Estructura

```
├── buscador.bat / menu.py          menú principal (también acepta arrastrar un Excel, .msg o PDF)
├── buscar_conjuntos_por_nombre.py  búsqueda tolerante a errores de escritura
├── modulos/
│   ├── datos.py, rutas.py          copia rápida y ubicación de carpetas
│   ├── buscador.py, salida.py      fichas, cruces y Excel de respuesta
│   ├── direcciones.py              partes de una dirección (base, torre, apartamento)
│   ├── audit_*.py                 requerimientos: lectura, análisis, oficio, correos, reiteraciones, seguimiento
│   └── notas.py                    notas de ajuste prorrateadas por mes
├── tests/                          pruebas unitarias (pytest)
├── config_ejemplo.py               plantilla de configuración
└── instalar.bat                    crea el entorno e instala dependencias
```

## Cómo usarlo

Requiere Windows con Outlook de escritorio y Word.

1. Copia `config_ejemplo.py` como `config.py` y revisa correos y firma.
2. Ejecuta `instalar.bat`.
3. Deja el catastro (.bz2) y los planos en las carpetas de datos, abre `buscador.bat` y corre la opción 1.
4. Después, cualquier opción. Para un requerimiento, arrastra el correo sobre `buscador.bat`.

Pruebas: `python -m pytest tests`

## Lo que sigue

Llevar el buscador a un portal web de solo lectura para que el equipo consulte sin depender de una persona.

## Sobre los datos

El repositorio no incluye datos de clientes, bases, planos, plantillas Word, rutas, correos ni credenciales de la empresa.
Los nombres de personas, empresas aliadas, sistemas internos y lugares se reemplazaron por roles o nombres genéricos
(`Regional A`, `Comercializadora`, `SISCOM`, `jefe@empresa.com`). Las cuentas y números que aparecen en el código y en las
pruebas son inventados.

---

**Andrés Felipe Galvis** · Ingeniero industrial · Analista de datos y automatización de procesos
[GitHub](https://github.com/afgalvis29)