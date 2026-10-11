"""Wrap a 256 px transparent PNG in the Windows ICO container format."""
from pathlib import Path
import struct

png = Path(__file__).with_name("postion-icon.png").read_bytes()
header = struct.pack("<HHH", 0, 1, 1)
entry = struct.pack("<BBBBHHII", 0, 0, 0, 0, 1, 32, len(png), 22)
Path(__file__).with_name("postion.ico").write_bytes(header + entry + png)
