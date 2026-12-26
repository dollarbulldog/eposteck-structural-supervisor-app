# Structural Check Supervisor
Public deployment source. Access to the hosted app requires verified Google login and an explicit email allowlist. No company rules, client drawings, project data or credentials are stored in this Git repository.

Deploy app.py with Streamlit Community Cloud, configuring secrets from the example. Use a dedicated private R2 bucket, with public access disabled and a scoped read/write credential. Set ADMIN_EMAILS to the authorized rule installer. On first login the admin uploads the separately supplied private rule JSON; the app creates system/rules.json in R2 only if absent. The app stops if rule retrieval or authentication configuration fails. Review projects are kept in account-isolated R2 prefixes.

AI-assisted review is preliminary only; it is not formal structural design approval. All technical findings, extracted values and code applicability require independent engineering verification.
