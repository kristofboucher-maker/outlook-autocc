# Auto CC for Outlook

A personal Outlook add-in. It adds a saved list of addresses in CC on every new
message, reply and forward, and checks again at Send.

- Runs in **new Outlook for Mac** (16.65+), new Outlook for Windows and Outlook on the web.
  Legacy Outlook for Mac can't run it.
- The addresses are saved in the add-in's settings, inside the mailbox. They are not in
  any file here, so the published folder holds nothing personal.
- The add-in only edits the message being written. It sends no data anywhere.

## How it behaves

| Situation | What happens |
|---|---|
| New message, reply, forward | The saved addresses are added in CC when it opens, unless they are already in To, CC or BCC. |
| One of them is missing at Send (removed by hand, an old draft…) | It is added back, then the message goes. Every sent message has them. |
| They can't be added at Send | A prompt: add them yourself, or Send Anyway. |
| Any add-in error | The mail is never blocked. |

## Files

- `docs/` is the published folder (the add-in itself): `commands.html` + `autocc.js` run the
  events, `settings.html` is the pane behind the **Auto CC** button, `assets/` holds the icons.
- `manifest.template.xml` â†’ `python make_manifest.py <https address of docs/> <version>` writes
  `manifest.xml`, the file you install with **Add from File**.
- `make_icons.py` redraws the icons.
- `test/mock-test.html` checks the logic with a fake Outlook. Run it in headless Edge:
  `msedge --headless=new --allow-file-access-from-files --virtual-time-budget=3000 --dump-dom file:///C:/Users/krist/OneDrive/outlook-autocc/test/mock-test.html`
  and look for `ALL PASSED`.

## Install (once the docs/ folder is online)

1. `python make_manifest.py https://<where docs/ is published> 1.0.0.0`
2. In a browser signed in to the work mailbox, open https://aka.ms/olksideload. Wait for the
   **Add-Ins for Outlook** pop-up, then **My add-ins â†’ Custom Addins â†’ Add a custom add-in â†’ Add from Fileâ€¦**
   and pick `manifest.xml`.
3. In Outlook, start a new message, click the **Auto CC** button (in the ribbon or the **â€¦** menu
   of the message), type the addresses (one per line) and click **Save**.
4. Test: close that draft, start a new message. The CCs should appear by themselves.

## Updating

Change files in `docs/`, publish them, then raise the version everywhere it appears:
`AUTOCC_VERSION` in `autocc.js`, the `?v=` on the `autocc.js` script tags in `commands.html` and
`settings.html`, and the manifest (`python make_manifest.py <address> 1.0.0.2`). Re-add the
manifest the same way, so Outlook drops its cached copy. The settings pane shows the version it runs.

## Troubleshooting

- `commands.html` must call `Office.onReady()`. Without it, Outlook can wait forever on the
  background page ("Auto CC is taking longer than expected" at Send, nothing at open).
- A bar at the top of the message says what happened: "Auto CC added … in CC", or the error.
  No bar and no CC on a new message means the background page never ran.
