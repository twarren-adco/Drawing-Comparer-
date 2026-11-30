"""Build the publishable artifact page: embeds the ADCO logos as data URIs.

    python artifact/build.py   ->  artifact/drawing-comparer.html
"""
import base64
import os
import time

HERE = os.path.dirname(os.path.abspath(__file__))
STATIC = os.path.join(HERE, "..", "app", "static")


def b64(name):
    with open(os.path.join(STATIC, name), "rb") as f:
        return base64.b64encode(f.read()).decode()


src = open(os.path.join(HERE, "drawing-comparer.src.html"), encoding="utf-8").read()
# Version: build date and time (UTC), shown on the page and printed in every report footer.
version = time.strftime("%Y.%m.%d-%H%M", time.gmtime())
out = (src.replace("__VERSION__", version).replace("__LOGO_WHITE__", "data:image/png;base64," + b64("adco-logo-white.png"))
          .replace("__LOGO_BLUE_B64__", b64("adco-logo.png")))
# adco-drawing-comparer.html is the current published page. drawing-comparer.html is the earlier link, kept
# unchanged so that a page someone still has open there is not reloaded under them.
with open(os.path.join(HERE, "adco-drawing-comparer.html"), "w", encoding="utf-8") as f:
    f.write(out)
print(f"Wrote artifact/adco-drawing-comparer.html ({len(out) // 1024} KB), version {version}")
