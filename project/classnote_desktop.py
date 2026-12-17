"""ClasseNote desktop shell: opens the hosted site in its own window."""
import os

import webview

URL = "https://ffotm.pythonanywhere.com"   # your hosted site

# Where the window keeps its cookies, so the teacher stays logged in.
DATA_DIR = os.path.join(
    os.environ.get("APPDATA") or os.path.expanduser("~"), "ClasseNote"
)
os.makedirs(DATA_DIR, exist_ok=True)

# Lets the Excel export download.
webview.settings["ALLOW_DOWNLOADS"] = True

webview.create_window(
    title="ClasseNote",
    url=URL,
    width=1400,
    height=900,
    min_size=(1000, 650),
    background_color="#f5f7fb",
)

webview.start(private_mode=False, storage_path=DATA_DIR)