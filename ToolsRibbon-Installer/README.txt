TOOLSRIBBON - INSTALL GUIDE
===========================
Adds a "My Tools" tab to Microsoft Word with the copy-editing tools.
Works for every document you open. Takes about 1 minute.

BEFORE YOU START
1. If you received this as a .zip: right-click the .zip file -> Properties ->
   tick "Unblock" (if you see it) -> OK.
2. Right-click the .zip -> Extract All. (Do not run INSTALL.bat from inside
   the zip window - extract it first.)
3. Close ALL Word windows (save your work first).

INSTALL
1. Open the extracted folder and double-click  INSTALL.bat
   - If Windows says "Windows protected your PC": click "More info",
     then "Run anyway".
2. Wait for the message "DONE".
3. Open Word. A "My Tools" tab should now be on the ribbon.

NODE.JS (only for the "Abbreviate" button)
The installer tells you if Node.js is missing and can install it for you
(press Y). If you skip it, every other button still works.
After installing Node.js, restart your PC (or sign out and in) once.

UPDATING TO A NEWER VERSION
Close Word and run INSTALL.bat from the new folder again. The old version is
kept as toolsRibbon.dotm.bak in the same folder.

UNINSTALL
Close Word, double-click UNINSTALL.bat.

TROUBLESHOOTING
- No "My Tools" tab: close Word completely (check Task Manager for WINWORD.EXE),
  run INSTALL.bat again, then reopen Word.
- Yellow/red bar saying macros are blocked: run INSTALL.bat again (it removes the
  "downloaded from internet" flag). If it still shows, your company may block
  macros by policy - ask IT to allow the Word STARTUP folder.
- A button says "macro cannot be found": the install is incomplete - run
  INSTALL.bat again with Word closed.
- Tools that need a style (JournalTitle, ArticleTitle, Surname...) only act on
  text that already has that style in the document.
