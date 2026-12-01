"""Public preview; issued private links use verified durable storage only."""
import os
import runpy
from pathlib import Path

import remote_store
if not remote_store.enabled():
    os.environ['SURVEY_DEMO_ONLY'] = '1'
else:
    os.environ.pop('SURVEY_DEMO_ONLY',None)
runpy.run_path(str(Path(__file__).with_name('app.py')), run_name='__main__')
