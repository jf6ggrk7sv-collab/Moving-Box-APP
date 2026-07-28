// Moving Box QR Cloud configuration
// 1) Create a Microsoft Entra app registration.
// 2) Add your GitHub Pages URL as a Single-page application redirect URI.
// 3) Add delegated Microsoft Graph permissions: User.Read and Files.ReadWrite.AppFolder.
// 4) Paste the Application (client) ID below.
window.MOVING_BOX_CONFIG = {
  clientId: "ed55201e-03f5-454b-b77c-395c15ddbd93",
  authority: "https://login.microsoftonline.com/common",
  graphScopes: ["User.Read", "Files.ReadWrite.AppFolder"],
  cloudFileName: "moving-data.json"
};
