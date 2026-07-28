# Moving Box QR Cloud V3

This version adds Microsoft sign-in and automatic OneDrive sync using Microsoft Graph.

## Privacy model

- The app code is public if hosted on GitHub Pages.
- The moving data is saved as `moving-data.json` in your private OneDrive app folder.
- The app requests `Files.ReadWrite.AppFolder`, so it is designed to read/write only its own app folder, not your whole OneDrive.
- QR codes are secure by default: they contain only the box ID, not the box contents.
- Anyone opening the public GitHub URL will need to sign in with Microsoft. If they sign in with their own account, they only access their own OneDrive app folder.

## Microsoft setup

1. Go to Microsoft Entra admin center.
2. Open App registrations.
3. Create a new registration named `Moving Box QR`.
4. Supported account types: choose the option that matches your account:
   - Personal Microsoft account: use personal Microsoft accounts if available.
   - Microsoft 365 work account: use single tenant if only you/your organisation will use it.
   - If unsure, use accounts in any organisational directory and personal Microsoft accounts.
5. In Authentication, add a platform: Single-page application.
6. Add your GitHub Pages URL as the redirect URI, for example:
   `https://yourusername.github.io/moving-box-qr/`
7. In API permissions, add delegated Microsoft Graph permissions:
   - `User.Read`
   - `Files.ReadWrite.AppFolder`
8. Copy the Application (client) ID.
9. Open `config.js` and replace `PASTE_YOUR_MICROSOFT_APPLICATION_CLIENT_ID_HERE` with your Client ID.
10. Upload all files to GitHub again.

## First use

1. Open the GitHub Pages URL.
2. Paste the same GitHub Pages URL under `GitHub Pages URL` and select `Save app URL`.
3. Select `Sign in with Microsoft`.
4. Create a box.
5. The app saves it locally and automatically uploads `moving-data.json` to the OneDrive app folder.
6. On another device, open the same URL, sign in with Microsoft, and the app loads your boxes from OneDrive.

## Important

If you already created QR codes with older versions, regenerate them with V3. V3 QR codes contain only the box ID and require sign-in to show the box contents.
