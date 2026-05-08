Publish this dashboard with GitHub Pages:

1. Create a new public GitHub repository.
2. Upload these files to the repository root:
   - `index.html`
   - `tgh_scenario_dashboard.html`
   - `build_tgh_scenario_dashboard.py` if you want to keep the generator with it
3. In GitHub, open `Settings` -> `Pages`.
4. Under `Build and deployment`, choose:
   - `Source`: `Deploy from a branch`
   - `Branch`: `main`
   - `Folder`: `/ (root)`
5. Save.
6. Wait about 1-3 minutes for GitHub Pages to publish.

Your public site URL will look like:

`https://YOUR-GITHUB-USERNAME.github.io/YOUR-REPO-NAME/`

Notes:

- `index.html` automatically redirects visitors to `tgh_scenario_dashboard.html`.
- If you later rebuild the dashboard, replace the HTML file in the repo and push the update.
