# BFAST logo vote

A static page where people vote on colour pairs for the allen institute/BFAST bike-wheel logo.

- `index.html` is the whole site. GitHub Pages serves it.
- `Code.gs` is the Google Apps Script that keeps the tally in a Google Sheet. The live copy runs in Apps Script. This file is a reference copy.

The page is made by `generate.py` in the logo project. Do not edit `index.html` by hand. Change the generator, rebuild, and copy the new `index.html` here.

Votes are stored by colour pair name, for example `blue-orange`. A change to the logo drawing keeps the votes.
