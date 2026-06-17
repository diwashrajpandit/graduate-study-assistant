
import subprocess
import sys
from pathlib import Path

folder = Path(__file__).resolve().parent
cmd = [
    sys.executable, "-m", "streamlit", "run", str(folder / "app.py"),
    "--server.port", "9020",
    "--server.address", "localhost"
]
print("Starting Graduate Study Assistant V11.2.1 FINAL RADIO FIXED...")
print("Running:", " ".join(cmd))
subprocess.run(cmd, cwd=str(folder))
input("Press Enter to close...")
