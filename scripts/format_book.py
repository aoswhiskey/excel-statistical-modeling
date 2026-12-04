"""Run the bundled formatter with its Windows fchmod compatibility shim."""
import os,runpy,sys
from pathlib import Path
helper=Path(sys.argv[1]);sys.argv=sys.argv[1:]
if not hasattr(os,'fchmod'):
    os.fchmod=lambda fd,mode: None
runpy.run_path(str(helper),run_name='__main__')
