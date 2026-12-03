"""Publish finished Office files in the destination directory."""
from contextlib import contextmanager
import os
from pathlib import Path
from tempfile import NamedTemporaryFile


@contextmanager
def staged_output(destination: Path, *, overwrite: bool = False):
    destination.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=destination.parent, prefix="~$sam-", suffix=destination.suffix,
                            delete=False) as handle:
        temporary = Path(handle.name)
    try:
        yield temporary
        if overwrite:
            os.replace(temporary, destination)
        elif os.name == "nt":
            # Windows refuses to rename over an existing file, including on SMB.
            os.rename(temporary, destination)
        else:
            os.link(temporary, destination)
    finally:
        temporary.unlink(missing_ok=True)
