# Teams for macOS (unofficial Electron wrapper)

An unofficial Electron desktop shell for Teams on the web. It bundles Chromium;
Edge and an installed PWA are not required. This is not a replacement implementation
of Teams or a Microsoft-supported Teams client.

## Run

Requires Node.js 22.12+ and npm.

```sh
npm ci
npm start
```

Sign in to Teams in the app window. Cookies and local storage persist across restarts
in `~/Library/Application Support/Teams Wrapper`, separately from your browser.
This original storage location is retained after renaming the app to preserve sign-in.
Use **Cmd+W** to close the focused window. Closing the main window hides it and
keeps Teams running; click the Dock icon to reopen it. Closing another window
ends its session, including any call running in it.
To quit, use **Teams > Quit Teams** or **Cmd+Q** twice within three seconds.
The first attempt shows a warning in the focused window's title bar.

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
  At most one web-initiated Teams or sign-in popup can be open at a time; close it
  before starting another sign-in. Repeated popup requests are suppressed to prevent
  window storms. The **New Teams Window** command is not subject to this limit.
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

No page has Node.js access or an exposed privileged JavaScript bridge. A sandboxed,
isolated preload handles only the companion-window navigation; the main process
validates its origin and app identifier. Chromium sandboxing,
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
```

The Electron smoke test uses a temporary profile, intercepts external links rather
than launching a real browser, and never signs into Teams.
The live test also uses a temporary profile and checks that Microsoft's sign-in
page stays stable in two windows; it requires network access but does not enter credentials.
It cannot verify an authenticated account or an organization's sign-in policy.
