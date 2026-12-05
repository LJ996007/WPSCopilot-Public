# Conventions

- The add-in is JavaScript. The local service is Node; the task pane is browser modules. Do not use COM, ActiveX, or Office automation.
- Read and change documents only through the WPS JS API inside the add-in.
- After source changes, run `npm run build`. It checks syntax and writes the generated catalogs under `src/addin`.
- Do not commit `.local/`, `.env`, logs, `artifacts/`, or those generated catalogs.
- Do not log or commit API keys.
