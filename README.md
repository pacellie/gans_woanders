# Trinkgeld

Streamlit app that splits a restaurant's daily tips among employees in proportion to the hours they worked (sick and vacation days don't count) and creates a weekly Excel report.

Live: https://ganswoanders-trinkgeld.streamlit.app/

## Dev container (recommended)

Open the repo in VS Code and run **Dev Containers: Reopen in Container** (or open it in GitHub Codespaces). The container installs the requirements and starts the app on http://localhost:8501.

Run the tests and the type check in the container's terminal:

```bash
pip install -r requirements-dev.txt
python -m pytest
python -m mypy
```

## Local

```bash
python -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt -r requirements-dev.txt
streamlit run main.py    # http://localhost:8501
python -m pytest
python -m mypy           # type check (strict, configured in mypy.ini)
```

## Deploy

Commit and push to `main`. Streamlit Community Cloud redeploys automatically.
