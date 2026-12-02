"""Writes build_info.py and BUILD.txt with the time of the last change (UTC), the same value in every build job."""
import os
import subprocess

here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
stamp = subprocess.check_output(["git", "log", "-1", "--format=%cd", "--date=format-local:%Y%m%d-%H%M%S"],
                                cwd=here, env=dict(os.environ, TZ="UTC")).decode().strip()
with open(os.path.join(here, "build_info.py"), "w", encoding="utf-8") as f:
    f.write(f'BUILD = "{stamp}"\n')
with open(os.path.join(here, "BUILD.txt"), "w", encoding="utf-8") as f:
    f.write(stamp + "\n")
print("build", stamp)
