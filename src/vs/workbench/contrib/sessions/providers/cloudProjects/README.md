# Cloud Projects

Cloud Projects are named groups of GitHub repositories with a coordinator agent. The coordinator starts worker sessions, and each project has Overview, Inbox, Workers, Library, Automations and Settings sections plus a coordinator chat. The feature lives in the Agents window and is off by default.

## Settings

- `sessions.cloudProjects.enabled` (default `false`, application scope) registers the provider, the project tree, the sections and the chat types. While it is off nothing is registered and no request is sent.
- `sessions.cloudProjects.useMockProvider` (default `false`, hidden from the Settings editor) replaces the service with in-memory sample data for the project list, sections, automations and both chat types. It only matters when the first setting is on.
- `sessions.cloudProjects.flatNavigation` (default `false`, experimental) is a prototype that replaces the project tree with one row per project and gives each project chat fixed tabs. See [Flat navigation](#flat-navigation).

## Running on sample data

Add both settings to your user `settings.json` and open the Agents window:

```json
{ "sessions.cloudProjects.enabled": true, "sessions.cloudProjects.useMockProvider": true }
```

Changes apply without a restart. The sample data lives in `common/*Mock*.ts`; its dates are relative to now.

## Where things are

Data, models and presentation logic are in `common/` (no DOM, covered by tests). Services and chat registration are in `browser/`. The views are in `src/vs/sessions/contrib/providers/cloudProjects/browser/`.

| Area | Code |
| --- | --- |
| Service, section registry, sessions provider | `browser/cloudProjectsService.ts`, `browser/cloudProjectsSessionsProvider.ts`, `browser/cloudProjectsProvider.contribution.ts` |
| Project tree, create/refresh actions | `cloudProjectsView.ts`, `cloudProjects.contribution.ts` (views folder) |
| Fixed tabs of a project chat, counts and Sessions list (flat navigation) | `cloudProjectsFixedTabs.ts`, `cloudProjectsInboxCounts.ts`, `cloudProjectsListVisibility.ts` (views folder) |
| Page tabs beside the coordinator chat | `cloudProjectsPagesService.ts`, `cloudProjectPageEditor.ts` (views folder); `common/cloudProjectsPages.ts` |
| Overview and Library | `cloudProjectOverview*.ts`, `cloudProjectLibrary*.ts`; `common/cloudProjectsOverview*.ts` |
| Inbox and Workers | `cloudProjectInbox*.ts`, `cloudProjectWorkers*.ts`; `common/cloudProjectsInboxModel.ts`, `cloudProjectsWorkersModel.ts` |
| Automations | `cloudProjectAutomation*.ts`; `common/cloudProjectsAutomations*.ts` |
| Settings | `cloudProjectSettings*.ts`; `common/cloudProjectsSettingsModel.ts` |
| Coordinator chat (own and shared) | `browser/cloudProjectsChat*.ts`, `browser/cloudProjectsSharedChat.contribution.ts`; `common/cloudProjectsChat*.ts` |

Each section registers itself with `ICloudProjectsService.registerSection`; the tree and the open-session requests go through the same service.

## Pages beside the chat

A section opens as a tab in the side pane, and the project's coordinator chat shows next to it. There is one tab per section and project. A worker conversation opens as another tab, so the coordinator stays visible. Both use the same chat session type: `cloudProjectsChatIdentity.ts` names each chat after the agent it talks to, and each open chat publishes its own model and effort pickers.

- Showing a chat follows up its undelivered messages, which can send them again. So opening a section leaves the current chat alone while `ICloudProjectsService.mayOpeningSend` says that could happen, and the page then says so and offers **Open Chat** (`cloudProjectChatNotice.ts`). Nothing is shown while `wouldOpeningSend` is still unknown.
- The tabs belong to the chat they were opened beside: they come back when that chat is shown again and after a reload. Settings is not restored.
- Closing the last tab closes the side pane, unless it still shows something else or several sessions are open side by side. Tabs replaced by switching chats don't close it.
- Opening or selecting Overview records that the user looked at the project. A tab that is restored does not.
- Overview lists a pull request as open only when GitHub says so, because the outputs of a project do not always report a merge. `CloudProjectPullRequestStates` reads them with the signed-in GitHub account, a few at a time and a limited number until the user asks for more. Those that can't be read are listed apart. On sample data nothing is read from GitHub.
- A coordinator chat is dated by its session's last activity, because a conversation does not change the project's own time. `CloudProjectsCoordinatorActivityReader` reads it after the project list, which never waits for it.
- The project tree selects the page in front, without taking focus or expanding a collapsed project. Tabs name the project only when pages of more than one project are open; the tooltip always does.
- The Inbox and Automations views are kept while another tab is in front, so typed text is not lost. They implement `reveal`. Switching to another chat closes the tabs, but what was typed into an Inbox reply or answer and into the automation form stays in memory (`ICloudProjectsDraftsService`, never written to storage) and comes back when the page is shown again. It is dropped when it is sent, saved or cancelled, when the item was answered or changed in the meantime, when the project is no longer listed, and when the window closes. Unsaved project memory and built-in agent instructions in Settings are kept the same way and come back when Settings is opened again, only if the saved text they were based on is unchanged. A tab closed by hand also keeps its draft. Credentials and secrets are never kept, and neither are short fields such as the worker limit, caps and environments.

## Flat navigation

With `sessions.cloudProjects.flatNavigation` on, the Projects view lists each project once: pinned, then recent, then the others. Opening one goes through `ICloudProjectsPagesService.openProject`, which shows its coordinator chat and side pane. The chat is held back under the same rule as above; then only Overview opens, as an ordinary tab with the notice.

- `CloudProjectsFixedTabsContribution` keeps Overview, Inbox, Workers, Library and Automations as the first tabs while the coordinator chat of a listed project is shown. They are ordinary page editors that also report `EditorInputCapabilities.CannotClose`, so the tabs are saved and restored with the chat like any other.
- Switching chats closes the outgoing tabs without force, which would keep tabs that can't be closed. So the capability is dropped as soon as another chat is shown, before its tabs are restored.
- Missing tabs are added only while the side pane is open, so a closed one stays closed and loads nothing.
- While those tabs are shown, tabs wrap onto another row (`enforcePartOptions({ wrapTabs: true })`), so a narrow side pane never scrolls one of them out of reach.
- The count on the row, the row's context menu and the chat's notice all open the fixed Inbox tab. Settings is an ordinary tab; it opens from the gear on the row, the context menu and the gear beside the tabs.
- The row and the Inbox tab show the same count, from `ICloudProjectsInboxCountsService`. It comes from the inbox summary, is refreshed every 30 seconds while either is visible, and follows the open Inbox at once.
- `CloudProjectsListVisibilityContribution` leaves the coordinator chats out of the Sessions list, which would repeat every project. The sessions stay published, so opening, restoring and links are unaffected. They are listed again when the setting is off, the Projects view is hidden or the projects can't be loaded. Editor windows have no Projects view, so they always list them. Worker and shared chats are never published as sessions.

## How requests reach the service

Windows cannot call the service directly, so every client takes an `ICloudProjectsRequestService` and uses its `fetch`. On desktop this is a `fetch` over the `cloudProjectsRequest` channel to the shared process (`platform/cloudProjects/common/cloudProjectsRequestIpc.ts`), which sends the request with `IRequestService`. The channel only accepts URLs under `CLOUD_PROJECTS_API_BASE_URL` (`https://api.github.com/takeoff/api/v1`). Read requests use the request service's default redirect handling and may follow redirects, including for downloads; writes set `followRedirects` to `0` and never follow redirects. A missing response is reported as a network error. The window adds the `Authorization` header from the signed-in GitHub account. On the web, requests fail with a "desktop only" error.

## Retries and unknown outcomes

- Reads are retried only as a normal refresh; reading a conversation never wakes the sandbox.
- Every write carries a stable idempotency id (`commandId` unless the endpoint says otherwise). `CloudProjectsApiClient.write` resends the identical body at most twice, waiting at least 400 ms (or `Retry-After`) and at most 10 s in total, and only after a network error, timeout, 408 or 5xx. A refusal with a known outcome is never resent.
- When the outcome is still unknown, user commands go through `runCloudProjectsWrite`, which asks before repeating the same command with the same id.
- Chat messages and model changes go through `CloudProjectsOutbox`: they are sent one at a time in order, an unknown outcome is resolved by reading the receipt (backing off to 60 s, giving up after 10 minutes), a session that was not ready is resent under a new id, and entries that were `sending` at startup become unknown. Cancels and model changes are never repeated automatically.

## Running the tests

The unit tests are in `test/common/` and `test/browser/`. With the usual runner:

```
./scripts/test.sh --run src/vs/workbench/contrib/sessions/providers/cloudProjects/test/common/<file>.test.ts
```

The `common` tests have no DOM or Electron dependency, so they also run bundled with esbuild and mocha (`--ui=tdd`) where Electron is not available.

## Known gaps

- Desktop only; the web build reports Cloud Projects as unavailable.
- Views have no DOM tests; only the logic in `common/` is tested.
- A session opened from the Inbox has no worker name, so its tab uses the project name.
- While a worker conversation is empty, the chat input's session target button still reads "Project Coordinator". The shared chat code names it after the session type, which coordinators and workers share.
- Sample data answers a sent message with a fixed, labelled reply and does not model long-running work or a changed model. Of the sample workers only the running one can be read; the others show that a conversation is unavailable.
