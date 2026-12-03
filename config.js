// IT Assets Dashboard - settings
// Your Microsoft 365 admin fills in clientId and tenantId after registering the app
// (see SETUP.md). The other values already point at the IT Portal file.
window.ITD_CONFIG = {
  // Application (client) ID from Microsoft Entra admin centre > App registrations
  clientId: '1f3eee71-2a98-48d3-8640-8b9716e04216',

  // Directory (tenant) ID from the same page. Only Praxis accounts can sign in.
  tenantId: '3ff0d950-c929-40cd-858d-6d3cbab9e019',

  // The page's own address. Leave empty to use the address it is opened from.
  // Must match the Redirect URI registered for the app exactly.
  redirectUri: '',

  // Where the asset file lives: ITPortal > Site Assets > Dashboard Data > IT_Assets.xlsx
  driveId: 'b!-B2ZTKV4DEiph0f06qqQhZafhdMINWBHpdTGAQTjd9yOZBQct6LaSIiInCvYhVe-',
  filePath: 'Dashboard Data/IT_Assets.xlsx',
  fileLink: 'https://praxisfoundation.sharepoint.com/sites/ITPortal/SiteAssets/Dashboard%20Data/IT_Assets.xlsx',
};
