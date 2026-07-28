// Moving Box QR Cloud configuration
// 1) Create a Microsoft Entra app registration.
// 2) Add your GitHub Pages URL as a Single-page application redirect URI.
// 3) Add delegated Microsoft Graph permissions: User.Read and Files.ReadWrite.AppFolder.
// 4) Paste the Application (client) ID below.
window.MOVING_BOX_CONFIG = {
  clientId: "d807fdf9-35c9-4d3b-8a9a-8ee2fa9a7b76",
  authority: "https://login.microsoftonline.com/common",
  graphScopes: ["User.Read", "Files.ReadWrite.AppFolder"],
  cloudFileName: "moving-data.json"
};
