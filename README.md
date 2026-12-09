# Teams-electron

An unofficial Electron desktop wrapper for Microsoft Teams on the web, built for macOS. It adds a native top tab bar with virtual chat tabs, dedicated views for sidebar apps like Copilot or Loop, default-browser external links, and macOS desktop controls. It bundles Chromium, so Edge or an installed PWA is not required. This is not affiliated with or supported by Microsoft.

## Download

Grab the latest macOS (Apple Silicon) `.dmg` from the [GitHub Releases](https://github.com/Baral-Labs/Teams-electron/releases/latest) page and drag `Teams.app` to `/Applications`.

Because builds use local ad-hoc signing instead of Apple notarization, macOS blocks the first launch. Either approve it in **System Settings > Privacy & Security > Open Anyway**, or run:

```sh
xattr -rd com.apple.quarantine /Applications/Teams.app
```

## Tabs and shortcuts

- **Chats (single renderer):** Single-click a chat to switch in the active tab. Double-click, **Cmd+Click**, or middle-click a chat to open it in a new virtual tab. **Cmd+T** or **+** also opens a lightweight chat tab on the primary view without spawning an extra renderer.
- **Sidebar apps (dedicated views):** **Cmd+Click** or middle-click any app in Teams' left sidebar (Copilot, Loop, Calendar, Teams) to open it in its own view so your Chat sidebar stays mounted and clickable. Closing that tab destroys its renderer and frees its memory.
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
This is a general warning, not call detection; disable it in Preferences if desired.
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

Tabs are virtual: one Teams renderer and one live view are shared within each
numbered window. They are not independent browser pages or independent calls.
The primary window's open tabs (up to 15), titles, Teams URLs, and pin state are
saved in local wrapper preferences and restored on restart. This can include chat
names and identifiers; no tab information is uploaded by the wrapper. Teams
may change its sidebar markup, which can affect row detection and unread dots.
Use another numbered window when you need an independent view or call.

Use **Teams** (the menu next to View) **> New Teams Window** or **Cmd+N**
to open another window with the same sign-in. Keep a call in one window and
open chat in the other; use the **Window** menu to switch between numbered
windows. The wrapper does not move an existing call into a different renderer.

When the live meeting's **Leave** control is visible, clicking an app in Teams'
left sidebar opens that app in a companion window instead of removing the meeting
view. Later sidebar clicks reuse that companion. Use **Teams > Return to Meeting
Window** or **Cmd+Option+R** to bring the preserved meeting window forward.
The windows share your sign-in; the call stays in its original renderer.
This integration recognizes Teams' current meeting and sidebar controls, does
not capture audio/video, and does not create a picture-in-picture video overlay.
Keyboard shortcuts, search results, and other in-page navigation are not redirected.
The return command remembers the meeting window until it is closed; it does not
assert that a call is still connected.
The sidebar-to-companion workflow has been checked in an authenticated meeting.
For navigation outside the sidebar, open another window before leaving the call
view. Teams updates may change the controls this integration recognizes.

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
from Activity Monitor's footprint.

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
  Sign-in is limited to one popup globally, while Teams popups are limited
  separately per originating window, with four web-created popups total.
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

## License

Licensed under the [GNU General Public License v3.0](LICENSE).
