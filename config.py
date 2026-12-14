from pathlib import Path

# Корневая папка проекта
BASE = Path(__file__).resolve().parent

# База данных Microsoft Access
DATABASE = BASE / "database" / "Base_GSO.accdb"

# Папка экспорта исходного кода
EXPORTS = BASE / "exports"

# Папка резервных копий
BACKUPS = BASE / "backups"

# Папка журналов
LOGS = BASE / "logs"