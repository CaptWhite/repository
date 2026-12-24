// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

const appId = import.meta.env.VITE_MS_CLIENT_ID?.trim();
const redirectUri = import.meta.env.VITE_REDIRECT_URI?.trim() ||
  'http://localhost:3000/auth/redirect';

if (!appId) {
  throw new Error('Falta VITE_MS_CLIENT_ID en el fichero .env del proyecto.');
}

const config = {
  // Vite solo expone al navegador las variables que empiezan por VITE_.
  appId,
  // La aplicación está configurada para cuentas Microsoft personales.
  authority: 'https://login.microsoftonline.com/consumers',
  redirectUri,
  userScopes: [
    'user.read',
    'mailboxsettings.read'
  ],
  scopes: [
    'user.read',
    'mailboxsettings.read',
    'Files.Read'
  ]
};

export default config;
