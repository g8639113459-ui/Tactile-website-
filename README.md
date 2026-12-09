# Tactile Factory OS

The factory app for Tactile Artworks: jobs and their stages, machine plan, daily log, stock, cut planner, site fixes, rework and safety.

- **No sign-in.** Open the team link on any phone, tablet or computer.
- **One live copy for everyone.** Every device sees the same jobs, stock and logs within seconds.
- **Works on a bad connection.** Changes are kept on the device and sent when the connection is back. The app opens without internet once it has been opened online.
- **The data stays in Tactile's own Google Drive**, in a Google Sheet, through the small script in `data-service/Code.gs`.

## How the link works

The team link looks like `https://…/?k=AKfyc…`. The part after `k=` is the address of the factory's data service. Whoever has the link can read and change the factory's data, so share it only with the team. This repository holds no data and no keys.

The owner link adds `&o=…`. It unlocks the owner tools (restore a backup, erase, archive old logs, remove many entries at once). The page removes it from the address bar after the first visit.

## Add it to a phone

1. Open the team link (or scan the QR code in **Settings → Team link**).
2. Android Chrome: menu → **Add to Home screen**. iPhone Safari: Share → **Add to Home Screen**.

## Updating the data service

Open the Google Sheet → Extensions → Apps Script, paste the new `Code.gs`, then **Deploy → Manage deployments → Edit → Version: New version → Deploy**. Editing the existing deployment keeps the same link.
