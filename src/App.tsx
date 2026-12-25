// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { BrowserRouter as Router, Routes, Route } from 'react-router-dom';
import { Container } from 'react-bootstrap';
import { MsalProvider } from '@azure/msal-react'
import { IPublicClientApplication } from '@azure/msal-browser';

import ProvideAppContext from './AppContext';
import ErrorMessage from './ErrorMessage';
import NavBar from './NavBar';
import Welcome from './Welcome';
import Calendar from './Calendar';
import Library from './Library';
import NewEvent from './NewEvent';
import { tabs } from './Tabs';
// @ts-ignore TypeScript does not have a declaration for this stylesheet import.
import 'bootstrap/dist/css/bootstrap.css';

// <AppPropsSnippet>
type AppProps = {
  pca: IPublicClientApplication
};
// </AppPropsSnippet>

export default function App({ pca }: AppProps): JSX.Element {
  return (
    <MsalProvider instance={pca}>
      <ProvideAppContext>
        <Router
          future={{
            v7_startTransition: true,
            v7_relativeSplatPath: true
          }}
>
          <NavBar />
          <Container as="main" className="app-main">
            <ErrorMessage />
            <Routes>
              <Route path="/"
                element={
                  <Welcome />
                } />
              <Route path="/calendar"
                element={
                  <Calendar />
                } />
              {tabs.map(tab => (
                <Route
                  key={String(tab.id)}
                  path={tab.navigation}
                  element={
                    <Library tab={tab} />
                  }
                />
              ))}
              <Route path="/newevent"
                element={
                  <NewEvent />
                } />
            </Routes>
          </Container>
        </Router>
      </ProvideAppContext>
    </MsalProvider>
  );
}
