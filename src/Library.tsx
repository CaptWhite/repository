// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { useEffect, useState, type MouseEvent } from 'react';
import { Alert, Spinner, Table } from 'react-bootstrap';
import { AuthenticatedTemplate } from '@azure/msal-react';

import { downloadPdf, getLibraryContents, getLocalResourceFile, LibraryEntry } from './GraphService';
import { useAppContext } from './AppContext';
import { TabDefinition } from './Tabs';

type LibraryProps = {
  tab: TabDefinition;
};

function formatSize(size?: number): string {
  if (size === undefined) {
    return '';
  }

  if (size < 1024) {
    return `${size} B`;
  }

  if (size < 1024 * 1024) {
    return `${(size / 1024).toFixed(1)} KB`;
  }

  return `${(size / (1024 * 1024)).toFixed(1)} MB`;
}

type LibraryNode = LibraryEntry & {
  children: LibraryNode[];
};

function buildLibraryTree(entries: LibraryEntry[]): LibraryNode[] {
  const roots: LibraryNode[] = [];
  const nodesByPath = new Map<string, LibraryNode>();

  for (const entry of entries) {
    const node: LibraryNode = {
      ...entry,
      children: []
    };
    const separatorIndex = entry.path.lastIndexOf('/');
    const parentPath = separatorIndex >= 0 ? entry.path.substring(0, separatorIndex) : '';
    const parent = nodesByPath.get(parentPath);

    if (parent) {
      parent.children.push(node);
    } else {
      roots.push(node);
    }

    nodesByPath.set(entry.path, node);
  }

  return roots;
}

function escapeHtml(value: string): string {
  return value.replace(/[&<>'\"]/g, character => ({
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    "'": '&#39;',
    '"': '&quot;'
  }[character] || character));
}

export default function Library({ tab }: LibraryProps): JSX.Element {
  const app = useAppContext();
  const [entries, setEntries] = useState<LibraryEntry[]>();
  const [expandedPaths, setExpandedPaths] = useState<Set<string>>(new Set());
  const [openingPdfId, setOpeningPdfId] = useState<string>();
  const [loading, setLoading] = useState(true);

  useEffect(() => {
    let active = true;

    const loadLibrary = async () => {
      if (!app.user) {
        return;
      }

      try {
        const resourceFile = getLocalResourceFile(tab.path, tab.resourceName);
        const libraryEntries = await getLibraryContents(
          resourceFile,
          tab.resourceName,
          tab.type,
          tab.url
        );
        if (active) {
          setEntries(libraryEntries);
        }
      } catch (err) {
        if (active) {
          const error = err as Error;
          app.displayError!(error.message);
        }
      } finally {
        if (active) {
          setLoading(false);
        }
      }
    };

    loadLibrary();

    return () => {
      active = false;
    };
  }, [app.user, tab.path, tab.resourceName]);

  const toggleFolder = (folderPath: string) => {
    setExpandedPaths(current => {
      const next = new Set(current);
      if (next.has(folderPath)) {
        next.delete(folderPath);
      } else {
        next.add(folderPath);
      }
      return next;
    });
  };

  const openPdf = async (event: MouseEvent<HTMLButtonElement>, entry: LibraryNode) => {
    event.preventDefault();

    // Open the tab synchronously so that popup blockers do not block it after
    // the asynchronous Graph download completes.
    const pdfWindow = window.open('', '_blank');
    if (!pdfWindow) {
      app.displayError!('El navegador ha bloqueado la nueva ventana del PDF.');
      return;
    }

    pdfWindow.opener = null;
    pdfWindow.document.write('<p style="font-family: sans-serif; padding: 2rem">Descargando PDF...</p>');
    setOpeningPdfId(entry.id);

    try {
      const pdfBlob = await downloadPdf(
        app.authProvider!,
        entry.id,
        entry.drivePath,
        entry.sharedUrl
      );
      const pdfUrl = URL.createObjectURL(pdfBlob);
      const title = escapeHtml(entry.name);
      const resourceTitle = escapeHtml(tab.displayName);

      pdfWindow.addEventListener('beforeunload', () => {
        URL.revokeObjectURL(pdfUrl);
      }, { once: true });

      pdfWindow.document.open();
      pdfWindow.document.write(`<!doctype html>
        <html lang="es">
          <head>
            <meta charset="utf-8">
            <meta name="viewport" content="width=device-width, initial-scale=1">
            <title>${title}</title>
            <style>
              :root { color-scheme: light; }
              * { box-sizing: border-box; }
              html, body { height: 100%; margin: 0; }
              body { background: #f4f6f8; color: #212529; font-family: system-ui, -apple-system, "Segoe UI", sans-serif; display: flex; flex-direction: column; }
              header { background: #212529; color: white; padding: 0.8rem 1.25rem; box-shadow: 0 2px 6px rgba(0,0,0,.2); }
              .application { font-size: .8rem; opacity: .75; margin-bottom: .15rem; }
              h1 { font-size: 1.15rem; font-weight: 500; margin: 0; overflow-wrap: anywhere; }
              .page-info { font-size: .78rem; opacity: .8; margin-top: .3rem; }
              main { flex: 1; min-height: 0; padding: 1rem; }
              iframe { display: block; width: 100%; height: 100%; min-height: 70vh; border: 0; background: white; box-shadow: 0 1px 5px rgba(0,0,0,.18); }
            </style>
          </head>
          <body>
            <header>
              <div class="application">React Graph Tutorial · ${resourceTitle}</div>
              <h1>${title}</h1>
              <div class="page-info">El número de página está disponible en la barra del visor PDF.</div>
            </header>
            <main>
              <iframe title="${title}" src="${pdfUrl}#toolbar=1&navpanes=0&view=FitH"></iframe>
            </main>
          </body>
        </html>`);
      pdfWindow.document.close();
    } catch (err) {
      pdfWindow.close();
      const error = err as Error;
      app.displayError!('No se pudo descargar el PDF: ' + error.message);
    } finally {
      setOpeningPdfId(undefined);
    }
  };

  const downloadFile = async (event: MouseEvent<HTMLButtonElement>, entry: LibraryNode) => {
    event.preventDefault();
    setOpeningPdfId(entry.id);

    try {
      const fileBlob = await downloadPdf(
        app.authProvider!,
        entry.id,
        entry.drivePath,
        entry.sharedUrl
      );
      const fileUrl = URL.createObjectURL(fileBlob);
      const link = document.createElement('a');
      link.href = fileUrl;
      link.download = entry.name;
      document.body.appendChild(link);
      link.click();
      link.remove();
      window.setTimeout(() => URL.revokeObjectURL(fileUrl), 1000);
    } catch (err) {
      const error = err as Error;
      app.displayError!('No se pudo descargar el archivo: ' + error.message);
    } finally {
      setOpeningPdfId(undefined);
    }
  };

  const renderNode = (node: LibraryNode, level: number): JSX.Element[] => {
    const isFolder = node.type === 'folder';
    const isPdf = node.mimeType === 'application/pdf' || node.name.toLowerCase().endsWith('.pdf');
    const isExpanded = expandedPaths.has(node.path);
    const rows: JSX.Element[] = [
      <tr key={node.id}>
        <td style={{ paddingLeft: `${1 + level * 1.5}rem` }}>
          {isFolder && (
            <button
              type="button"
              className="btn btn-link btn-sm p-0 me-1 text-decoration-none"
              onClick={() => toggleFolder(node.path)}
              aria-expanded={isExpanded}
              aria-label={isExpanded ? `Contraer ${node.name}` : `Expandir ${node.name}`}
              title={isExpanded ? 'Contraer carpeta' : 'Expandir carpeta'}
            >
              <span aria-hidden="true" style={{ display: 'inline-block', width: '1rem' }}>
                {isExpanded ? '⌄' : '›'}
              </span>
            </button>
          )}
          {isFolder ? '📁 ' : isPdf ? '📄 ' : '🎵 '}
          {!isFolder ? (
            <button
              type="button"
              className="btn btn-link btn-sm p-0 align-baseline text-start"
              onClick={event => isPdf ? openPdf(event, node) : downloadFile(event, node)}
              disabled={openingPdfId === node.id}
              title={isPdf ? 'Abrir PDF' : 'Descargar archivo'}
            >
              {openingPdfId === node.id ? 'Descargando...' : node.name}
            </button>
          ) : (
            node.name
          )}
        </td>
        <td>{node.path}</td>
        <td>{!isFolder ? formatSize(node.size) : ''}</td>
      </tr>
    ];

    if (isFolder && isExpanded) {
      for (const child of node.children) {
        rows.push(...renderNode(child, level + 1));
      }
    }

    return rows;
  };

  const tree = entries ? buildLibraryTree(entries) : [];

  return (
    <AuthenticatedTemplate>
      <div className="resource-header">
        <div>
          <div className="resource-eyebrow">RECURSO DE ONEDRIVE</div>
          <h1>{tab.displayName}</h1>
          <p className="text-muted mb-0">
          Carpetas y archivos de <code>{tab.resourceName}</code>. Los ficheros se descargan desde OneDrive.
          </p>
        </div>
        {entries && entries.length > 0 && (
          <div className="resource-count">{entries.length.toLocaleString('es-ES')} elementos</div>
        )}
      </div>

      {loading && (
        <div className="d-flex align-items-center gap-2">
          <Spinner animation="border" size="sm" />
          <span>Leyendo la biblioteca...</span>
        </div>
      )}

      {!loading && entries && entries.length === 0 && (
        <Alert variant="info">
          No se han encontrado carpetas ni archivos en <code>{tab.resourceName}</code>.
        </Alert>
      )}

      {!loading && entries && entries.length > 0 && (
        <div className="library-table-wrapper">
        <Table striped hover responsive size="sm" className="library-table align-middle">
          <thead>
            <tr>
              <th>Nombre</th>
              <th className="library-path-column">Ruta</th>
              <th>Tamaño</th>
            </tr>
          </thead>
          <tbody>
            {tree.flatMap(node => renderNode(node, 0))}
          </tbody>
        </Table>
        </div>
      )}
    </AuthenticatedTemplate>
  );
}
