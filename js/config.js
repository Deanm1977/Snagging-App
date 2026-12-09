// Team settings. While these are empty the app works on its own, on one phone.
// Fill them in to switch on Microsoft 365 sign-in and SharePoint sharing.
export const CONFIG = {
  // From Entra admin centre > App registrations > Snagging app > Overview.
  clientId: '',
  tenantId: '',
  // The SharePoint site that holds the snags, e.g. https://yourcompany.sharepoint.com/sites/Snagging
  siteUrl: '',
};

export const teamMode = () => Boolean(CONFIG.clientId && CONFIG.tenantId && CONFIG.siteUrl);
