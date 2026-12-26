# Teams-electron

An unofficial Electron desktop wrapper for Microsoft Teams on the web, built for macOS. It adds a native top tab bar with virtual chat tabs, dedicated views for sidebar apps like Copilot or Loop, default-browser external links, and macOS desktop controls. It bundles Chromium, so Edge or an installed PWA is not required. This is not affiliated with or supported by Microsoft.

## Download

Grab the latest macOS (Apple Silicon) `.dmg` from the [GitHub Releases](https://github.com/Baral-Labs/Teams-electron/releases/latest) page and drag `Teams.app` to `/Applications`.

Because builds use local ad-hoc signing instead of Apple notarization, macOS blocks the first launch. Either approve it in **System Settings > Privacy & Security > Open Anyway**, or run:

```sh
xattr -rd com.apple.quarantine /Applications/Teams.app
```

## Tabs and shortcuts

- **Chats (virtual, shared primary renderer):** Single-click a chat to switch in the active tab. Double-click, **Cmd+Click**, or middle-click a chat to open it in another virtual tab. **Cmd+T** or **+** also opens a lightweight chat tab on the primary view without spawning an extra renderer. Chat tabs share that one primary renderer, so they are not independent pages or calls.
- **Sidebar apps (dedicated views):** **Cmd+Click** or middle-click any app in Teams' left sidebar (Copilot, Loop, Calendar, Teams) to open it as a dedicated tab with its own view/renderer in the same window, hidden while another tab is shown, so your Chat sidebar stays mounted and clickable. Closing that tab destroys its renderer and frees its memory.
- **Shortcuts:** **Cmd+1-9** jump to tabs, **Cmd+Shift+[ / ]** and **Ctrl+Tab** cycle tabs, **Cmd+Shift+T** reopens a closed tab, **Cmd+W** closes the active tab (or hides the main window when one tab remains), and **Cmd+N** opens another Teams window. Teams' own **Cmd+E**, **Cmd+K**, and **Cmd+G** shortcuts stay untouched.

## Run from source

Requires Node.js 22.12+ and npm.

```sh
npm ci
npm start
```

Sign in to Teams in the app window. Cookies and local storage persist across restarts
in `~/Library/Application Support/Teams Wrapper`, separately from your browser.
This original storage location is retained after renaming the app to preserve sign-in.
Use **Cmd+W** to close the active unpinned tab when there is more than one tab.
With one tab, it closes the focused window. Closing the main window hides it and
keeps Teams running; click the Dock icon to reopen it. Closing another Teams window
asks for confirmation by default, because it can end a call or unsaved work.
The warning mentions the call when Teams shows **Leave**. You can disable the
warning in Preferences.
Authentication popups can close automatically to finish sign-in without this warning.
To quit, use **Teams-electron > Quit** or **Cmd+Q** twice within three seconds.
The first attempt shows a visible three-second reminder without taking keyboard
focus, along with a tab-bar warning and beep.

## Chat tabs

The native top bar provides virtual tabs within each numbered Teams window. It
does not replace Teams' own left sidebar. Single-click a chat or channel to use
the current tab; double-click, Command-click, or middle-click a sidebar row to
open it in another tab (or focus an existing tab for that chat). Switching tabs
uses the sidebar when possible and does not reload Teams. If a chat cannot be
found there, the wrapper may navigate to its saved Teams URL. During a call it
will not make that fallback navigation, and displays a hint instead.

Use **Cmd+T** for a new tab, **Cmd+Shift+T** to reopen a closed tab,
**Cmd+1–8** to select a tab, **Cmd+9** for the last tab, and **Cmd+Shift+[ / ]**
or **Ctrl+Tab / Ctrl+Shift+Tab** to move between tabs. **Cmd+[ / ]** goes back
or forward, and **Cmd+R / Cmd+Shift+R** reloads. Right-click a tab to pin,
unpin, duplicate, or close tabs. Pinned tabs stay on the left and cannot be
closed with plain Cmd+W. Teams' Cmd+E, Cmd+K, and Cmd+G remain available.

Tabs are hybrid within each numbered window. Chat tabs are virtual over the
one shared primary renderer: switching clicks the matching sidebar row in the
same Teams page when possible, without reloading. Sidebar-app tabs are
dedicated views, each with its own renderer in that window. The primary
window's open tabs (up to 15), titles, Teams URLs, and pin state are saved in
local wrapper preferences and restored on restart. This can include chat
names and identifiers; no tab information is uploaded by the wrapper. Teams
may change its sidebar markup, which can affect row detection and unread dots.
Use another numbered window when you need a separate renderer.

Use **Teams** (the menu next to View) **> New Teams Window** or **Cmd+N**
to open another window with the same sign-in. Keep a call in one window and
open chat in the other; use the **Window** menu to switch between numbered
windows. The wrapper does not move an existing call into a different renderer.

### Meetings in 0.5.0: handling and limits

Recovery help only; it cannot create a call or guarantee a stage. Only a
trusted click on a visible, enabled English **Meet now** starts pending
recovery (notice after ~2.5s, expires after 3 minutes). **Find meeting**
restores the exact window/tab/view and reveals Teams' **Join**, **Join now**,
or **Return to meeting** control: scrolling to and focusing it, never clicking
it. It never focuses **Leave** or the **In this call** participant indicator.
When **Leave** shows live, **Return to meeting** simply reveals that
window/tab/view.

Without a native control, **Open chat in new window** opens a companion at
the saved chat route if available, otherwise in a clean Teams window, leaving
the origin untouched; it never auto-joins. Protected renderers block
chat/tab switching and reloads while live or pending; use **Cmd+N** separately.

A trusted intent may use a dedicated meeting slot, but the global popup cap
remains **FOUR** even with the dedicated slot; an existing meeting popup is
focused, not duplicated. Detection is English/DOM-only and **Leave** proves
no audio/video, so other languages or Teams changes may defeat it.

## Desktop preferences and shortcuts

Open **Teams-electron > Preferences...** with **Cmd+,** for launch at login,
notification preferences, the optional menu-bar icon, and the additional-window close warning. Permission
statuses and buttons link directly to the relevant macOS System Settings panes;
the app does not reset system permissions.

Numbered Teams windows remember their normal size, position, zoom, maximized
state, and **Window > Always on Top** setting. Geometry is fitted to connected
displays when a saved monitor is unavailable. Settings are reused in creation
order on the next launch; additional windows and calls are not automatically
reopened. Web-created authentication/meeting popups retain their requested sizes
but are not saved as numbered window layouts.

The Dock context menu and optional menu-bar icon provide Show Teams, New Teams
Window, Return to Meeting Window, open-window shortcuts, Preferences, and
Diagnostics. Use **View > Zoom In/Out/Actual Size** for independent window zoom.
The menu-bar icon is off by default and can be enabled in Preferences; the Dock
menu remains available either way.

**Settings > Diagnostics...** opens an opt-in CPU/resident-memory monitor.
It samples every two seconds only after **Start Monitoring**, pauses while
hidden, and stops when closed. Samples remain in that window; nothing is
persisted or uploaded. Summed resident memory includes shared pages and differs
from Activity Monitor's footprint. The same samples show local, in-memory
meeting counters (reset on restart), which count wrapper decisions and DOM
sightings only — not successful joins, ringing, or audio: `intents` trusted
Meet now clicks recorded; `intentCancelled` intents cancelled by navigation,
destruction, or a newer intent before a popup used them; `intentExpired`
intents whose popup was not taken within 15 seconds; `popupAllowed` intent
popups allowed within the global popup cap of FOUR; `popupFocused` blocked
intent popups that refocused an existing meeting popup; `popupBlocked`
intent popups blocked or failed with nothing to focus; `stageSeen` renderers
first seen live (once per renderer).

If preferences are damaged, startup offers to reset only wrapper preferences
or quit. Reset preserves the damaged file as `settings.damaged-*.json` in the
profile directory and does not erase Teams sign-in or storage.

## Install as a macOS app

```sh
npm run pack
```

Copy `Teams.app` from `dist/mac-arm64/` (Apple Silicon) or `dist/mac/`
(Intel) into `/Applications`. Build on the Mac architecture you intend to use.
For a disk image, run `npm run dist`.

Builds use local ad-hoc signing, not an Apple Developer identity or notarization.
macOS may require approving a
local build in **System Settings > Privacy & Security**. Do not disable Gatekeeper
globally. Distributed builds should be signed and notarized; replace the
`build.mac.identity` setting with your own Developer ID configuration for distribution.

The app icon is Microsoft's official Teams artwork, downloaded from the
[Teams web manifest](https://teams.cloud.microsoft/v2/manifest.json):
[1024-pixel macOS icon](https://teams.public.onecdn.static.microsoft/evergreen-assets/icons/apple/teams-icon-pwa-v2025-1024.png).
The original is stored in `build/teams.png`; `build/teams.icns` is the macOS
multi-resolution conversion. Microsoft retains rights to the Teams name and artwork;
this wrapper is unofficial and is not affiliated with or endorsed by Microsoft.

## Links and sign-in

- Teams pages stay inside the app; external HTTP/HTTPS links open through macOS
  in your default browser. SharePoint and Office document links count as external.
  Embedded frame redirects stay in the app rather than opening browser windows;
  Teams and its authentication providers can use these frames during sign-in.
- Microsoft Safe Links open in that browser unchanged, preserving your organization's
  link protection. Email and telephone links use their default macOS applications.
- Microsoft sign-in pages and sign-in popups stay inside the app so cookies and
  authentication callbacks work. Blank authentication popups are permitted only
  from Teams or Microsoft sign-in pages. Popup windows have the same navigation rules.
  Sign-in is limited to one popup globally, while Teams popups share a
  global cap of FOUR web-created popups total, even when a pending trusted
  Meet now intent uses the dedicated meeting slot (see Meetings above).
  Teams popups preserve requested dimensions. Repeated requests and nested
  popup chains cannot bypass the creation limits.
  The **New Teams Window** command is not subject to these limits.
- File, JavaScript, data, and custom app-protocol links are blocked. The app does not
  register `msteams:` or try to launch the official Teams client. Blocked requests
  produce a console warning once per protocol per app run, not a modal alert;
  repeated native-app probes cannot interrupt Teams. Only the protocol is logged,
  never full URLs that could contain sign-in tokens.

The explicit Teams and Microsoft sign-in hostname lists live in `src/policy.cjs`.
Federated sign-in using an organization's own identity-provider domain may require
adding that exact HTTPS hostname to `AUTH_HOSTS`; do not allow arbitrary domains.
Some organizations require an approved browser or managed client. This wrapper
does not bypass Conditional Access, device compliance, or other sign-in policies.

### Passkey sign-in limitation

The wrapper does not currently support macOS platform passkeys or Touch ID for
Microsoft sign-in. Its Electron WebAuthn platform authenticator is not configured;
using an existing system passkey also requires Microsoft to authorize the app's
signed identity for its login domain. Choose another sign-in method if your
organization permits it. Otherwise, use a supported browser or Microsoft client.
Signing in through a separate browser does not sign in this wrapper.

## Calls, permissions, and limitations

Camera/microphone access is restricted to Teams pages and uses macOS permission
prompts. To request these permissions before joining a call, use **Teams > Request
Camera and Microphone Access...**. If access was previously denied, enable it in
**System Settings > Privacy & Security > Camera/Microphone**.
Requests across windows share a serialized queue, with concurrent requests for
the same device sharing one native request.
Teams can request notifications. Actual calling and notification behavior
depends on Teams web, your account, and macOS settings; verify these after signing in.
The wrapper grants web notification requests from Teams origins, but macOS controls
whether alerts are displayed in **System Settings > Notifications > Teams**.
Use **Settings > Teams Notifications** to enable or disable Teams web notification
permissions. This does not change macOS settings or the diagnostic test notification.
Use **Settings > Launch at Login** to control whether the installed app starts when
you sign in to macOS. macOS may require approval in **System Settings > General >
Login Items**; this setting is unavailable when running Electron from the source.
Use **Teams** (the menu next to View) **> Send Test Notification** to request a
test notification; macOS may ask for permission the first time. If no alert appears,
check macOS notification settings and Focus mode.
Teams' own **Settings > Notifications and activity** controls which events generate
notifications. Closing the window keeps the app running; quitting it stops it.
Screen sharing uses the macOS system picker when available (macOS 15+); if the
picker is unavailable, the request fails visibly rather than choosing a screen
automatically. System audio sharing is not guaranteed.

No page has Node.js access. Remote Teams/authentication pages have no exposed
privileged JavaScript bridge. The local tab bar and Preferences/Diagnostics pages use
narrow bridges restricted to their exact windows and local main-frame URLs. A sandboxed,
isolated preload handles companion-window and virtual-tab integration; the main process
validates the sender and permitted URLs. Chromium sandboxing,
context isolation, TLS validation, and web security remain enabled. The user agent
uses the bundled Chromium version without Electron/app tokens for web compatibility;
this does not make Electron an officially supported Microsoft browser.

Only the navigation and packaging behavior can be checked without your account.
Authenticated sign-in, calls, notifications, and sharing need a manual check.
Microsoft documents Teams web's supported browsers and feature limitations here:
<https://learn.microsoft.com/en-us/microsoftteams/teams-client-web>.

There is no automatic updater. Keep Electron current, rebuild, and replace the
installed app to receive Chromium security fixes.

## Development checks

```sh
npm test
npm run test:electron
npm run test:live
npm run test:meetings
npm run bench
npm run pack && npm run test:packaged
```

The Electron smoke test uses a temporary profile, intercepts external links rather
than launching a real browser, and never signs into Teams.
The live test also uses a temporary profile and checks that Microsoft's sign-in
page stays stable in two windows; it requires network access but does not enter credentials.
It cannot verify an authenticated account or an organization's sign-in policy.
The packaged check launches the built app with a disposable profile and a
temporary loopback-only diagnostic endpoint, checks startup and renderer
isolation, then closes it and removes the profile. It does not use your sign-in.
`npm run test:meetings` runs the instant-meeting, meeting-recovery, and
performance Electron tests against local/mock fixtures: trusted vs. synthetic
Meet now clicks, **Find meeting** revealing (never clicking) native **Join**,
live-vs.-recovery priority, the explicit chat-reopen request, the dedicated
meeting popup slot within the FOUR-popup cap, and call-time reporting
throttles. `npm run bench` runs a
synthetic loopback workload (180-row sidebar, 10 virtual chats sharing the
primary renderer, 2 dedicated views, timed DOM mutations, canvas-capture
video, and a simulated hang-up button; 2-second warm-up, 8-second sample) and
reports local fixture CPU/memory. Neither uses a real account or call, and
bench figures are not measured real-call data.

## License

Licensed under the [GNU General Public License v3.0](LICENSE).
