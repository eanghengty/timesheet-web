# Timesheet Dashboard

Vue + Vite dashboard for importing, reviewing, editing, and exporting timesheet workbooks.

## Local development

```bash
npm install
npm run dev
```

## Build

```bash
npm run build
```

## Host on GitHub Pages

This repo is configured to deploy automatically to GitHub Pages from the `main` branch.

1. Create a new GitHub repository and push this project to it.
2. In GitHub, open `Settings` > `Pages`.
3. Under `Build and deployment`, set `Source` to `GitHub Actions`.
4. Push to `main` again if needed, or run the `Deploy GitHub Pages` workflow manually from the `Actions` tab.
5. Wait for the workflow to finish. GitHub will give you the live site URL on the Pages screen.

The app uses a relative Vite base path, so it will work whether the site is hosted at the root domain or under a repository subpath.
