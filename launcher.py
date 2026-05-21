import sys
import os
from streamlit.web import cli as stcli

def resolve_path(path):
    if getattr(sys, "frozen", False):
        basedir = sys._MEIPASS
    else:
        basedir = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(basedir, path)

if __name__ == "__main__":
    # Point to the bundled main.py
    main_script = resolve_path("main.py")
    
    # Configure Streamlit arguments
    sys.argv = [
        "streamlit",
        "run",
        main_script,
        "--global.developmentMode=false",
    ]
    
    sys.exit(stcli.main())
