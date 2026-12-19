import { Alert } from 'react-bootstrap';

import { TabDefinition } from './Tabs';

type SharedResourceProps = {
  tab: TabDefinition;
};

export default function SharedResource({ tab }: SharedResourceProps): JSX.Element {
  return (
    <div className="mb-3">
      <h1>{tab.displayName}</h1>
      <Alert variant="info">
        <p className="mb-2">
          Recurso compartido de OneDrive: <strong>{tab.resourceName}</strong>
        </p>
        {tab.path && (
          <p className="mb-2">
            Ruta del recurso: <code>{tab.path}</code>
          </p>
        )}
        {tab.url && (
          <p className="mb-2">
            Enlace compartido configurado: <code>{tab.url}</code>
          </p>
        )}
        <p className="mb-0">
          Página: <code>{tab.navigation}</code>
        </p>
      </Alert>
    </div>
  );
}
