"""Community Cloud entrypoint: interactive preview, no research response collection."""
import os
import runpy
from pathlib import Path

os.environ['SURVEY_DEMO_ONLY'] = '1'
runpy.run_path(str(Path(__file__).with_name('app.py')), run_name='__main__')
