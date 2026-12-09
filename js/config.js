// Team settings. While these are empty the app works on its own, on one phone.
// Fill them in to switch on Microsoft 365 sign-in and SharePoint sharing.
export const CONFIG = {
  // From Entra admin centre > App registrations > Snagging app > Overview.
  clientId: '53595807-0856-45cb-a40f-6d536bcaa3f6',
  tenantId: 'ed617b6f-e385-4c57-bae5-ccd67c493d09',
  // The SharePoint site that holds the snags, e.g. https://yourcompany.sharepoint.com/sites/Snagging
  siteUrl: 'https://relectrical.sharepoint.com/sites/Snagging',
};

export const teamMode = () => Boolean(CONFIG.clientId && CONFIG.tenantId && CONFIG.siteUrl);
