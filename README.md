# ClickUp Governance Scraper

Exporta la configuracion de un Workspace de ClickUp mediante las APIs v2 y v3 y genera CSV, JSON, reportes de gobernanza y, opcionalmente, un archivo Excel consolidado.

## Requisitos

- Python 3.9 o posterior.
- Acceso a un token personal de ClickUp.
- Opcional: `openpyxl` para generar el Excel consolidado.

## Configuracion

No guardes el token en el archivo Python. Configuralo como variable de entorno:

```powershell
$env:CLICKUP_API_TOKEN = "tu_token"
$env:CLICKUP_WORKSPACE_ID = "id_opcional"
```

En sistemas Unix:

```bash
export CLICKUP_API_TOKEN="tu_token"
export CLICKUP_WORKSPACE_ID="id_opcional"
```

## Uso

```bash
python Gobernanza_Scrapper.py
python Gobernanza_Scrapper.py --space-ids 123,456
python Gobernanza_Scrapper.py --include-tasks
python Gobernanza_Scrapper.py --include-archived
```

El script solo realiza solicitudes GET y no modifica los datos de ClickUp.

## Notas de seguridad

- Nunca publiques ni incluyas tu token personal en commits.
- Rota el token si alguna vez fue compartido o expuesto.
