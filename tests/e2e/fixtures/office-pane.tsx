import { createRoot } from 'react-dom/client';
import App from '../../../src/App';
import { createDemoBridge } from '../../../src/office/demo';
import type { HostKind } from '../../../src/core/types';
import '../../../src/styles.css';

// Renders the workbench the way an Office host does, so e2e tests measure the real task-pane CSS.
const requested = new URLSearchParams(location.search).get('host');
const host: HostKind = requested === 'excel' || requested === 'powerpoint' ? requested : 'word';
createRoot(document.getElementById('root')!).render(
  <App officeBridge={{ ...createDemoBridge(host, () => {}), mode: 'office' }} />,
);
