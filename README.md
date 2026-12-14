# Thesis Showcase

A customer document review process demo and local PDF workbench.

## GitHub Pages

The static showcase is published at <https://haifengxu1127-oss.github.io/thesis-showcase/>.
GitHub Pages can display the process demo, but it cannot run the Node.js API used by
the PDF workbench or its SharePoint/OpenAI integrations.

## Run the workbench locally

On Windows, install Node.js 22 or later and run `Start PDF workbench.cmd`. The launcher
starts a local-only server at `http://127.0.0.1:8765`.

Use personal or synthetic test data only. Do not paste company SharePoint links or upload
company files. When cloud analysis is configured, selected test files or text are sent
to OpenAI.
