# Receivables Monitor · Suministros Atlántico

[![CI](https://github.com/serg-es-sh/receivables-monitor/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/serg-es-sh/receivables-monitor/actions/workflows/ci.yml)
![Python 3.11](https://img.shields.io/badge/python-3.11-blue.svg)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

**A quién llamar hoy y a quién no servir a crédito.**  
Script de solo lectura que consulta facturas y abonos pendientes en **Holded API v2**, los cruza con la hoja de cartera que mantienen los comerciales (`cartera_clientes.xlsx`), genera un informe Excel listo para imprimir en A4 y envía a cada comercial su lista diaria por Telegram.

[English version (README.en.md)](README.en.md)

---

## Por qué no son «recordatorios automáticos»

Holded ya permite enviar recordatorios de pago a clientes y filtrar facturas vencidas. Este proyecto **no escribe en el ERP ni envía nada a los deudores**: resuelve lo que queda fuera de Holded (comercial asignado, límite de crédito interno, promesas de pago telefónicas y facturas en disputa) y entrega acciones concretas al equipo interno.

- Solo peticiones `GET` (lectura).
- «Retener crédito» es una recomendación; la decisión final es humana.
- Aritmética monetaria 100 % en `Decimal` (sin `float` ni `pandas`).
- **Privacidad:** los datos de clientes no salen del equipo local, salvo los resúmenes enviados por Telegram (desactivables omitiendo `--send`).

> **Estado de validación:** Probado contra una simulación basada en la especificación oficial (`mock_api/openapi_holded.json`); pendiente de validar con una cuenta real de Holded.  
> **Nota sobre `--date`:** La API devuelve el saldo pendiente actual, por lo que `--date` ajusta únicamente el cálculo de antigüedad de la deuda y no reconstruye saldos históricos.

---

## Reglas de decisión

- **Llamar hoy:** deuda vencida sin disputa, menos los abonos abiertos y las promesas vigentes, a partir de 50 €. Una promesa sin importe cubre toda la deuda; una parcial, solo su importe.
- **Prioridad:** primero las promesas incumplidas; después, euros-día (importe × días de retraso).
- **Retener crédito:** deuda neta por encima del límite, o al menos 300 € con más de 60 días de retraso.
- El Excel incluye a **todos** los clientes; el mensaje de Telegram muestra los 10 primeros e indica cuántos quedan.
- Un comercial no configurado, un límite vacío o una fecha ilegible nunca se ignoran en silencio: aparecen en «Calidad de datos».

Umbrales y comerciales se configuran en `config/settings.yaml`.

---

## Antes y después

![Antes: facturas en Holded y acuerdos en un Excel manual](docs/antes.png)

![Hoja Llamar hoy en Excel](docs/llamar_hoy.png)

![Resumen y alerta diaria en Telegram](docs/despues.png)

---

## Inicio rápido (sin cuenta de Holded)

```bash
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\Activate.ps1
pip install -r requirements.txt

python generate_demo.py
python -m mock_api --fail rate-limit,server-error
```

En una segunda terminal:

```bash
python -m receivables --source mock --date 2027-01-11 --locale es
```

El informe se guarda en `out/cobros_2027-01-11_es.xlsx` con 5 hojas (`Resumen`, `Llamar hoy`, `Retener crédito`, `Facturas`, `Calidad de datos`).

Para activar el envío por Telegram, copie `.env.example` a `.env`, configure `TELEGRAM_BOT_TOKEN` y los `chat_id`, y ejecute con `--send`. Un segundo envío el mismo día se omite automáticamente gracias al registro en SQLite (`out/state.db`); use `--force` para forzar el reenvío.

## Tests

```bash
pytest -v
```