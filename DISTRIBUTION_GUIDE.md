# LabOS Distribution Guide

## Goal

Distribute LabOS like a downloadable Windows app from a website.

There are now two installers:

- `LabOS Server` for the main lab computer
- `LabOS Client` for the other staff computers

## How It Works

1. Install `LabOS Server` on the main always-on computer in the lab.
2. Launch it and note the network address, for example `http://10.96.47.199:3000`.
3. Install `LabOS Client` on the other Windows computers.
4. The downloaded client is preconfigured to connect to that server address automatically.
5. If the server address ever changes, staff can update it from inside the client app.
6. After that, the client opens directly into LabOS like a normal desktop app.

The client app does not create its own database. It connects to the main LabOS Server.

## Build The Installers

```powershell
npm install
npm run build:win
```

This creates:

- `dist/server/LabOS-Server-Setup-2.0.0.exe`
- `dist/client/LabOS-Client-Setup-2.0.0.exe`

Before the client build runs, LabOS now generates `electron/client-default.json` using:

- `LABOS_DEFAULT_SERVER_URL` if you set it
- otherwise the current machine's first detected IPv4 address on port `3000`

## Prepare A Website Download Folder

```powershell
npm run build:release
```

This creates:

- `dist/download-site/index.html`
- `dist/download-site/LabOS-Server-Setup-2.0.0.exe`
- `dist/download-site/LabOS-Client-Setup-2.0.0.exe`

Upload the contents of `dist/download-site/` to your website or shared hosting.

## Recommended Rollout

- Server PC: install `LabOS Server`
- Staff PCs: install `LabOS Client` from the website bundle
- Emergency fallback: staff can still use a browser and go to `http://<server-ip>:3000`

## Notes

- The server computer must stay on while the lab is using LabOS.
- The client app stores only the saved server address on each machine.
- The server app keeps the database on the server machine.
- If the server PC gets a different IP address later, rebuild the client installer or update each client's saved server address.
