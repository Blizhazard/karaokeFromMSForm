# karaokeFromMSForm
Round Robin System to load karaoke songs from MS Form input

Karaoke System
==============
Reads MS Forms XLSX export, manages a round-robin queue by singer name,
and opens the song via a provided link (col I) or a YouTube search (col G).

MS Forms XLSX column layout (1-indexed):

  Col E (5)  → Singer name

  Col G (7)  → Song title

  Col I (9)  → Optional direct link (YouTube, Spotify, etc.)

Usage:

  pip install openpyxl

  python Main.py [REPLACE WITH MS FORM OUTPUT FILE].xlsx

  Or just run without arguments to try the built-in demo.

   Commands:  [Enter] = play next   |  q = quit   |  s = skip   |  h = history

delete the log file to reset the "played" record

log file used to track which song has been played so it doesn't reset if closed mid way through