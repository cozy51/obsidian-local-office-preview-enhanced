# Release Checklist

Use this checklist before each GitHub release.

1. Update versions:

   - `manifest.json`
   - `package.json`
   - `package-lock.json`
   - `versions.json`
   - `CHANGELOG.md` (a `## <version>` section; it becomes the release notes)

2. Build and audit:

   ```powershell
   npm install
   npm run build
   npm test
   npm audit
   ```

3. Confirm release files exist:

   ```text
   main.js
   manifest.json
   styles.css
   ```

4. Commit the rebuilt `main.js` and merge to `main`. The `Release` workflow
   (`.github/workflows/release.yml`) then creates a GitHub release whose tag exactly matches
   the `manifest.json` version (no `v` prefix), with `main.js`, `manifest.json` and `styles.css`
   attached. BRAT installs and updates from these assets. Merges that do not change the version
   do not create a release. The workflow does not run `npm test`, so run it in step 2.

5. Confirm that the workflow succeeded and the release has all three assets. It stops without
   publishing if the version files disagree or the committed `main.js` does not match the source.

6. For the first community-directory submission, submit the GitHub repository at:

   ```text
   https://community.obsidian.md/plugins
   ```
