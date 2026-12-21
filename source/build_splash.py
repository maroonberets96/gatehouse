"""Runs PyInstaller (build_exe.bat calls this) with a moving progress bar added to its loading screen.

The loading screen is a small Tcl script the .exe starts on a thread of its own, before it unpacks
itself. That makes it the one thing that can keep moving the whole way: while the .exe unpacks, and
while the app is busy building its screens. PyInstaller has no option for this, so the bar's script
is added to the one it generates.

The app sends "fraction|words" (splash_step in gatehouse.py). The bar eases towards that
fraction, slowing as it nears it, so it glides and never overtakes the real progress. The loader
also sets its text to empty at the start, so anything not in that form is ignored; bar_tick books
its next tick first, as a Tcl error in a timer ends the chain with nothing to show for it.
The bar's position must match make_splash.py. No comments in the script: PyInstaller's clean-up
collapses it line by line. The loader loses the script's last line, so that line must be one the
script can do without (set bar_started): with bar_tick last, the bar never starts.
"""

import sys

from PyInstaller.__main__ import run
from PyInstaller.building import splash_templates

BAR_SCRIPT = r"""
set bar_now 0.0
set bar_target 0.5
.root.canvas create rectangle 60 188 60 194 -fill "#00adb5" -width 0 -tags bar_fill
.root.canvas create text 280 214 -text "Starting…" -fill "#9a9aa5" -font {{Segoe UI} 10} -tags bar_words
proc bar_message {args} {
    global status_text bar_target
    set parts [split $status_text "|"]
    if {[llength $parts] != 2 || ![string is double -strict [lindex $parts 0]]} {
        return
    }
    set bar_target [lindex $parts 0]
    .root.canvas itemconfigure bar_words -text [lindex $parts 1]
}
trace add variable status_text write bar_message
proc bar_tick {} {
    global bar_now bar_target
    after 16 bar_tick
    set rate [expr {$bar_target >= 1 ? 0.2 : 0.02}]
    set bar_now [expr {$bar_now + ($bar_target - $bar_now) * $rate}]
    .root.canvas coords bar_fill 60 188 [expr {60 + 440 * $bar_now}] 194
}
bar_tick
set bar_started 1
"""

original = splash_templates.build_script


def build_script(*args, **kwargs):
    return original(*args, **kwargs) + "\n" + BAR_SCRIPT


splash_templates.build_script = build_script
run(sys.argv[1:])
