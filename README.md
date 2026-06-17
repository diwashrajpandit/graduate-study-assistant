# Graduate Study Assistant V11.2 PPT DOMAIN FIXED

Open:
1. Extract ZIP.
2. Double-click START_HERE.py.
3. Browser opens at http://localhost:9020

Requires:
python -m pip install streamlit pymupdf python-docx requests

Optional:
python -m pip install python-pptx

Fix from V11.1:
- Fixed false leak-check warning for biology/cancer PPT slides.
- Cancer/cell-cycle slide decks are now classified as molecular/biology content.
- PPT decks with terms like DNA, p53, Ras, mutation, carcinogen, oncogene, tumor suppressor, cell cycle, methylation, and HPV no longer trigger the non-molecular leak warning.
- Content check now recognizes PPT lecture decks correctly.
