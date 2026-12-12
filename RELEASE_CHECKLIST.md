# Release Checklist

Use this checklist before each GitHub release.

1. Update versions:

   - `manifest.json`
   - `package.json`
   - `package-lock.json`
   - `versions.json`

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

4. Create a GitHub release whose tag exactly matches `manifest.json` version.

5. Attach these files as individual release assets:

   ```text
   main.js
   manifest.json
   styles.css
   ```

6. For the first community-directory submission, submit the GitHub repository at:

   ```text
   https://community.obsidian.md/plugins
   ```
