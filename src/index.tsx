// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import React from 'react';
import ReactDOM from 'react-dom/client';

import {
  PublicClientApplication,
  EventType,
  EventMessage,
  AuthenticationResult
} from '@azure/msal-browser';

import config from './Config';
import './index.css';
import App from './App';
import reportWebVitals from './reportWebVitals';

// <MsalInstanceSnippet>
const msalInstance = new PublicClientApplication({
  auth: {
    clientId: config.appId,
    authority: config.authority,
    redirectUri: config.redirectUri
  },
  cache: {
    cacheLocation: 'sessionStorage',
    storeAuthStateInCookie: true
  }
});

const root = ReactDOM.createRoot(
  document.getElementById('root') as HTMLElement
);

async function startApplication() {
  // MSAL Browser debe inicializarse antes de utilizar cualquier otra API.
  await msalInstance.initialize();

  // Recuperar la cuenta activa de la sesión del navegador, si existe.
  const accounts = msalInstance.getAllAccounts();
  if (accounts.length > 0) {
    msalInstance.setActiveAccount(accounts[0]);
  }

  msalInstance.addEventCallback((event: EventMessage) => {
    if (event.eventType === EventType.LOGIN_SUCCESS && event.payload) {
      const authResult = event.payload as AuthenticationResult;
      msalInstance.setActiveAccount(authResult.account);
    }
  });

  root.render(
    <React.StrictMode>
      <App pca={msalInstance} />
    </React.StrictMode>
  );

  reportWebVitals();
}

startApplication().catch((error) => {
  console.error('No se pudo inicializar MSAL:', error);
});
