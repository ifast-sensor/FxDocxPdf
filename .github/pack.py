"""Pack the tested Release binaries with links pinned to the source commit."""

import os
from pathlib import Path
import re
import subprocess
from zipfile import ZipFile


project = "src/FxDocxPdf/FxDocxPdf.csproj"
version = subprocess.check_output(
    ["dotnet", "msbuild", project, "-nologo", "-getProperty:PackageVersion"],
    text=True,
).strip()
tag = os.getenv("RELEASE_TAG")
if tag and (not re.fullmatch(r"v[0-9]+\.[0-9]+\.[0-9]+", tag) or tag != f"v{version}"):
    raise SystemExit(f"Release tag {tag!r} must match stable package version v{version}.")

commit = subprocess.check_output(["git", "rev-parse", "HEAD"], text=True).strip()
repo = "ifast-sensor/FxDocxPdf"


def absolute_link(match):
    target = match.group(1)
    path = target.split("#", 1)[0]
    if not Path(path).is_file():
        raise SystemExit(f"Missing README link target: {path}")
    if path.endswith((".png", ".docx", ".pdf")):
        return f"](https://raw.githubusercontent.com/{repo}/{commit}/{target})"
    return f"](https://github.com/{repo}/blob/{commit}/{target})"


output = Path("artifacts/packages").resolve()
output.mkdir(parents=True, exist_ok=True)
readme = output / "README.md"
markdown = Path("README.md").read_text(encoding="utf-8")
readme.write_text(re.sub(r"\]\((?![a-zA-Z]+:|#)([^)]+)\)", absolute_link, markdown),
                  encoding="utf-8")
subprocess.run([
    "dotnet", "pack", project, "-c", "Release", "--no-build", "-o", str(output),
    f"-p:PackageReadmePath={readme}", f"-p:RepositoryCommit={commit}",
], check=True)

with ZipFile(output / f"FxDocxPdf.{version}.nupkg") as package:
    for name in ("lib/net6.0/FxDocxPdf.dll", "lib/net8.0/FxDocxPdf.dll", "LICENSE", "NOTICE"):
        package.getinfo(name)
    if package.read("README.md") != readme.read_bytes():
        raise SystemExit("The package does not contain the prepared README.")
