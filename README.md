# AMH Hub

One Streamlit app, two tools:

- **Daily report** – any staff member with the hub password.
- **Company revenue** – needs a second password (FINANCE_PASSWORD).

Add a new tool: make a folder under `modules/`, add `runner.py` + `page.py` + `notebook/`, then add one `st.Page(...)` line in `app.py`.

Passwords are set in Streamlit **Settings -> Secrets** (see `.streamlit/secrets.toml.example`).
