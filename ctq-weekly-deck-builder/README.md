# CTQ Weekly Report Deck Builder

A public Streamlit application for entering CTQ Q1-Q13 audit results, reviewing scores, maintaining monthly pass-rate data, and exporting an editable PowerPoint.

## Deploy
1. Open https://share.streamlit.io and sign in with GitHub.
2. Select repository: rsnwf/bc-grade-monitoring
3. Select branch: main
4. Set the app file path to: ctq-weekly-deck-builder/app.py
5. Deploy.

## Important data note
This starter version keeps audit records in the active Streamlit session only. It does not write records to a shared database or guarantee persistence after a session ends. Do not enter confidential or personal information into this public app. A shared database and access controls should be configured before using it as an official company record system.
