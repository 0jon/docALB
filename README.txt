PERskripta - Translation Tool
=============================

This folder contains the standalone executable and source code for PERskripta.

HOW TO RUN ON MACOS
-------------------
1. Ensure the "English Manuals of Experiments" folder is located in the SAME directory as the "PERskripta" executable.
   
   Structure should look like this:
   /YourFolder
      |-- PERskripta (executable)
      |-- English Manuals of Experiments/
      |-- translation_inventory.json (optional, will be regenerated if missing)

2. Open Terminal.
3. Navigate to this folder.
4. Run: ./PERskripta

HOW TO RUN ON WINDOWS
---------------------
See BUILD_WINDOWS.txt for instructions on how to build the .exe file from the source code provided here.

FILES INCLUDED
--------------
- PERskripta: The macOS executable app.
- perskripta.py: The Python source code (use this to build on Windows).
- requirements.txt: Python dependencies list.
- BUILD_WINDOWS.txt: Instructions for Windows users.
- translation_inventory.json: The current database of files to translate.
