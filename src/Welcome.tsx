// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// <WelcomeSnippet>
import {
  Button,
  Container
} from 'react-bootstrap';
import { AuthenticatedTemplate, UnauthenticatedTemplate } from '@azure/msal-react';
import { useAppContext } from './AppContext';

export default function Welcome() {
  const app = useAppContext();

  return (
    <div className="welcome-panel">
      <Container fluid className="px-0">
        <div className="welcome-eyebrow">MICROSOFT GRAPH · ONEDRIVE</div>
        <h1>Tu repositorio personal</h1>
        <p className="lead welcome-lead">
          Consulta tus recursos, explora carpetas y abre tus documentos desde un único lugar.
        </p>
        <AuthenticatedTemplate>
          <div className="welcome-user-card">
            <div className="welcome-user-icon">{(app.user?.displayName || 'U').charAt(0).toUpperCase()}</div>
            <div>
              <h4>Hola, {app.user?.displayName || 'usuario'}</h4>
              <p>Selecciona un recurso en la barra superior para comenzar.</p>
            </div>
          </div>
        </AuthenticatedTemplate>
        <UnauthenticatedTemplate>
          <Button className="welcome-action" onClick={app.signIn!}>Iniciar sesión</Button>
        </UnauthenticatedTemplate>
      </Container>
    </div>
  );
}
// </WelcomeSnippet>
