LEVISOL PRODUCTION & DISTRIBUTION PLANNING TOOL
=================================================

WHAT THIS IS
A monthly decision-support tool: it computes inventory norms (reorder point,
safety stock, days of cover) and a least-cost production & distribution plan
for all 100 SKUs across 3 plants, 2 hubs, and 10 CFAs.

HOW TO RUN IT (no coding needed after these one-time setup steps)

1. Install Python 3.9+ if you don't already have it (python.org).
2. Open a terminal / command prompt in this folder.
3. One-time setup:
       pip install -r requirements.txt
4. Every time you want to use the tool:
       streamlit run app.py
   This opens the tool in your web browser automatically (usually at
   http://localhost:8501). Leave the terminal window open while you use it.

USING THE TOOL
- The tool loads with the case's data file ("Supporting data.xlsx") already
  built in, so it works immediately.
- To use a different month's data, prepare a file in the exact same layout
  (same sheet names and columns) and upload it in the left-hand sidebar.
- To test a quick "what if" scenario (a capacity cut, a demand shift, a
  transport-cost change), either:
    a) use the sliders in the sidebar (demand scale, penalty weights), or
    b) edit the tables directly on the "Editable Inputs" tab (plant
       capacities, production costs, every transport rate), or
    c) upload a modified data file.
- Click "Run Optimisation" on the "Run & Results" tab. A plan appears in
  under a minute, with a cost breakdown, a flow map, full production and
  routing tables, and a list of anything left unmet (with its cost).
- Click "Download full results as Excel" to save the plan.

IF SOMETHING GOES WRONG
- "streamlit: command not found" -> use `python -m streamlit run app.py`
  instead.
- The tool never shows a hard error for "too much demand" -- it always
  returns a plan and simply reports what could not be supplied and why.
  If you see a Python error/traceback, it almost always means the uploaded
  data file's sheet names or columns were changed -- check them against
  the bundled "Supporting data.xlsx" as the reference layout.

WHAT'S INSIDE
  app.py                 the tool itself
  Supporting data.xlsx   the bundled case dataset (default input)
  requirements.txt       Python packages needed
