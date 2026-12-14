# Two bootloaders share a single copy of the runtime and application.
from pathlib import Path

here = Path(SPECPATH)
a = Analysis([str(here / "launcher.py")], pathex=[str(here.parent)])
pyz = PYZ(a.pure)


def executable(name, console):
    return EXE(
        pyz, a.scripts, [], exclude_binaries=True, name=name,
        console=console, upx=False,
    )


bundle = COLLECT(
    executable("TrgID_Sync", False), executable("TrgID_Sync_CLI", True),
    a.binaries, a.datas, name="TrgID_Sync", upx=False,
)
