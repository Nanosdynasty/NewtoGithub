from pathlib import Path
import sys


APP_DIR = Path(__file__).parent / "monthly_report_collector_app"
sys.path.insert(0, str(APP_DIR))

from monthly_report_collector_app.app import main


if __name__ == "__main__":
    main()
