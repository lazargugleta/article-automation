# Local checks

- Run `python -m unittest -v test_prompt_pipeline` from this folder with Python 3.11 or later, `openpyxl` and `python-docx`. The tests use temporary workbooks and a simulated Gemini process. Keep real workbooks, API keys, source articles and generated drafts out of Git.
- The prompt pipeline sends the outline task to Gemini and prepares the article prompt for Claude. Check the saved prompt for the selected outline. A supplied `--guideline-file` takes priority. On Windows, resolve the `npx` launcher before starting it from Python.
- The GUI regenerates both company guides in `claude_project_instructions/` from `prompt_pipeline.py`. Edit the templates first, regenerate both files and check their diffs. The separate `claude_project_instructions.md` is a reusable guide.
