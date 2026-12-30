# Cloud Projects desktop capture

This reconstructed script captures an existing Agents Window with the mock provider. It is not the script used for the earlier screenshots, and has not been validated against every subsequent UI change. It saves only views whose expected headings are visible; inspect every image for private data and rendering problems before sharing.

Build the checkout and prepare an isolated profile with `sessions.cloudProjects.enabled` and `sessions.cloudProjects.useMockProvider` set to `true`. Use a profile without credentials and block external network access; the script blocks the service endpoint only after it attaches. Launch an Agents Window using the repository launcher, for example:

```bash
mkdir -p .build/cloud-projects-profile/User
printf '%s\n' '{"sessions.cloudProjects.enabled":true,"sessions.cloudProjects.useMockProvider":true}' > .build/cloud-projects-profile/User/settings.json
node scripts/code-oss-launcher/launch.ts --repo "$PWD" --agents --session-title 'Cloud Projects capture' --source-user-data-dir "$PWD/.build/cloud-projects-profile" --disable-workspace-trust -- --no-sandbox
```

Use the `cdpPort` printed in the launcher JSON, and keep the window running while capturing:

```bash
node scripts/cloud-projects-capture.mjs <cdpPort>
```

Images are written to `.build/cloud-projects-capture/`. If a section cannot open, the script reports an error instead of presenting the unchanged window as a successful capture. Clean up the launched run using the launcher's `runDir` and `node scripts/code-oss-launcher/cleanup/cleanup.ts <runDir>`.

The earlier desktop captures were made from `cloud-projects` at `03d46fa10b0` plus an uncommitted `tree.setInput(ROOT)` change, with Electron under Xvfb, an isolated profile, and mock Cloud Projects data. Inbox and Workers were quick picks at that revision. The coordinator chat did not open; the provider at that revision returned no sessions. Automations did open on desktop, although its web-harness capture was blank.
