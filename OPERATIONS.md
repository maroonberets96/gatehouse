Gatehouse
=================

Rent & deposits, laundry tokens (Maple Court), keys, post and the visitor book, for the 12 High Street office.
Double-click "Gatehouse.exe" to start. Nothing needs installing.

Handy to know
  Search (top bar, or Ctrl+K) looks through every log at once: names, flats, addresses, receipt and
  slip numbers, companies and notes. Tap a result to open it.
  Cash can't be taken out of the drawer (petty cash, paying out an overspend, voids) beyond what the
  app says is in it. If the real drawer holds more, press Count cash on the Drawer screen first.
  When a rent tenant leaves, open Rent > More > Tenants and press Move out: they come off the list but can
  still be found to take arrears. Then Add the new tenant and pick the property (empty ones first).
  To refresh tenants and properties together, import Omni's DataGrid export in Settings > Rent tenants.
  Cleaner > Reports (office staff) shows visits, time on site, rooms done in full, missed tasks and
  supplies for any dates. Tap a cleaning visit to see every room and task ticked or missed.
  Cleaner > Email supplies (office staff, with a PIN; the cleaner doesn't see it) emails the office
  manager the supply requests still to be ordered through Outlook on this PC. Who it goes to is set
  in Settings > Supplies email, which also has a Send a test email button.
  Tap a supply request to mark it ordered or delivered (staff PIN). This works from the Cleaner
  screen too, without unlocking the rest of the app.
  The idle screen shows the notice board (void properties: property, void date, target relet) under
  the clock. Any staff PIN edits it, from Home > Notice board or Edit notice board on the idle screen.

Folders
  data\       Settings, staff PINs and every log. ESSENTIAL: never delete or edit by hand.
  receipts\   Every rent receipt as issued (PDF), by year. "petty cash" holds receipt photos from the camera.
  banking\    Banking sheets for rent deposits and token takings (PDF), by year.
  keys\       Key slips printed for contractors to sign (PDF), by year.
  reports\    Monthly summaries (PDF), by year. Last month's is made the first time the app opens in a
              new month; any month can be made again from Home > Monthly summary.
  backups\    A copy of each log every day (last 60 kept).
  source\     The program's code, only needed to change or rebuild the app.
    imports\  The Excel lists the property and contractor lists were imported from.

Moving to another PC
  Close the app (Settings > Exit the app, admin PIN), copy this whole folder, and use only the new copy from then on.
  Run it from a local folder (e.g. C:\Gatehouse), not from OneDrive.
  Needs Windows 10/11, a PDF viewer (Edge is fine) and the default printer set up.
  Rent receipts print straight to the default printer, so set that to the office printer.
  The cash drawer's USB trigger is found automatically, or set it in Settings > Cash drawer.
  On a touch screen PC, tick Settings > General > Touch screen (on-screen keyboard, number pad
  for PINs, bigger buttons). The mouse and keyboard still work with it on.

Updating the live PC to a new version
  1. Test the new version on the test copy first.
  2. On the live PC, open Settings (admin PIN) and press Exit the app.
  3. Rename its "Gatehouse.exe" to "Gatehouse.exe.old" (a way back if needed).
  4. Copy ONLY the new "Gatehouse.exe" into its place, then start it.
  Never copy data\, receipts\, banking\, keys\, reports\ or backups\ from the test copy: that would
  overwrite the live records with test ones. New versions create any new files they need.

Rebuilding the .exe after a change
  Needs Python with: pip install pyserial pyinstaller pillow reportlab openpyxl opencv-python-headless pywin32
  Close the app, then run source\build_exe.bat.
