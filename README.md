# Route Operations Automation

Aplicacion local para convertir exportaciones GPS en reportes semanales de rutas y eventos operativos.

> **English summary:** Python application that transforms GPS telemetry exports into structured weekly route reports.

![Vista principal](docs/screenshot.png)

## Caso de uso

La herramienta identifica salidas, arribos, detenciones, estancias, pernoctas y regreso a base. Despues escribe los eventos en una plantilla Excel conservando estructura y formato.

La version publica usa nombres, unidades, ubicaciones y coordenadas completamente sinteticos.

## Flujo

```mermaid
flowchart LR
    GPS["Exportaciones GPS XLSX"] --> Parser["Parser y normalizacion"]
    Parser --> Trips["Deteccion de viajes y paradas"]
    Trips --> Report["Reporte Excel estructurado"]
    Web["Interfaz web local"] --> Parser
```

## Decisiones tecnicas

- calculo Haversine para proximidad geografica;
- reglas temporales para diferenciar detenciones, estancias y pernoctas;
- tolerancia a viajes abiertos y dias extra de telemetria;
- preservacion de estilos de una plantilla Excel;
- servidor local limitado a `127.0.0.1`.

## Ejecutar la demo

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python demo/create_demo.py
python custodias_app/app.py
```

Abre `http://127.0.0.1:39217` y genera el reporte con los archivos ficticios incluidos por la demo.

## Pruebas

```bash
python -m pytest
```

## Privacidad

Este repositorio fue creado como snapshot publico sin historial operativo. No contiene ubicaciones, unidades, clientes ni exportaciones reales.

## Tecnologias

Python, `openpyxl`, HTML/CSS/JavaScript, procesamiento geoespacial y reglas de negocio.

## Autor

[Jaime Leonardo Gonzalez Garcia](https://github.com/JLeonardoGG)

## Licencia

MIT
