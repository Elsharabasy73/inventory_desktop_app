# ISLA Inventory Collector — How to use

## What's in this folder
-  ISLA_Inventory.exe   → the program (already contains everything it needs)
-  inventory.xlsx       → YOUR inventory workbook (the program edits this file)
-  backup\              → created automatically; a timestamped copy of the xlsx
                           is saved here before every change (never delete it all)

Copy BOTH files (and the folder as a whole) to the USB drive.

## On any PC
1. Plug the USB in, open the folder, double-click ISLA_Inventory.exe.
   Windows asks for administrator rights — press Yes (needed for full
   hardware info such as monitor serials).
2. The program auto-loads inventory.xlsx from the same folder.
3. Click "Scan this PC" — it collects:
      - Laptop or Desktop: Brand, Model, Part, Serial, Size, CPU, CPU Gen,
        Ram, Ram Gen, Vga, Vga Brand, CD
      - Every attached monitor (brand / model / serial / size)
      - USB printers (serial often not visible in Windows — type it when needed)
      - Network: Network Name (WiFi SSID or LAN), IP, MAC
4. Type the red-marked fields by hand: Name (the normal/person name) and
   E Code. "Device Name" is filled automatically with the computer name —
   for Laptop/Desktop rows; you can edit either field before saving.
5. Press "Save to sheet" on each item.
      - New device      → normal row added
      - Same serial, no change → NOT added; instead the device row's
        Network/IP columns are refreshed  (+ entry logged in Networks sheet)
      - Same serial, CHANGED data → a NEW row is added and highlighted RED,
        the GUI lists exactly what changed — updating/deleting the old
        row stays manual (open Excel yourself)
6. "Networks" sheet = history: every network combination the device was
   ever seen on (Date, Name, E Code, Serial, Item Type, Network, IP, MAC).

## Tips
- If monitor serials come out empty → type them manually (if you pressed
  No at the admin prompt, a "Run as Administrator" button appears).
- Drop-down fields use the options in the List sheet. A value marked with
  * is not in the List and will be added as a new option when saved.
- If the xlsx is open in Excel when you save → close Excel first; the
  program will warn you and nothing is corrupted.
- First run on a new PC: Windows SmartScreen may show "Windows protected
  your PC" → press More info → Run anyway (the exe is built for you, not
  downloaded).
- The program works even when the PC has no Excel and no Python installed.
- Keep a copy of this folder; every save also adds a safe backup.
