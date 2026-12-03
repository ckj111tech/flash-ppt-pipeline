#!/usr/bin/env python3
"""画布契约回归：16:9 = 1280x720 px = 12192000x6858000 EMU，pt = px * 0.75。"""
import sys
from pptx import Presentation
from pptx.util import Emu

DECK = sys.argv[1] if len(sys.argv) > 1 else "examples/mini-deck.pptx"

p = Presentation(DECK)
assert abs(p.slide_width - Emu(12192000)) < 2, p.slide_width
assert abs(p.slide_height - Emu(6858000)) < 2, p.slide_height
print("canvas ok", p.slide_width, p.slide_height)
