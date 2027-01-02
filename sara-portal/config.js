// Project portal page - settings. This public folder holds only the sign-in door.
// The portal file and each person's entries stay in the private SharePoint site, in a folder of their own.
window.DOOR = {
  clientId: '86f71c37-9409-4485-8c32-43c8d774dc70',
  tenant: 'remwo.in',
  siteId: 'remwo.sharepoint.com,d58fa770-6bd0-48e9-be7f-520cdeff22b8,73a733dc-d0d9-496e-8c4e-646eeeb381b8',
  folder: '10 Akshay Project Portal',
  file: /^REMWO Project Portal v(\d+(?:\.\d+)*)\.html$/i,
  keys: ['marks', 'pct', 'notes', 'feed', 'seed', 'choice', 'reg']
};
