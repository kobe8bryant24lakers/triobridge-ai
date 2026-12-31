import { createRoot } from 'react-dom/client';
import App from '../../../src/App';
import { createDemoBridge } from '../../../src/office/demo';
import type { HostKind } from '../../../src/core/types';
import '../../../src/styles.css';

// Renders the workbench the way an Office host does, so e2e tests measure the real task-pane CSS.
const asked = new URLSearchParams(location.search);
const requested = asked.get('host');
const host: HostKind = requested === 'excel' || requested === 'powerpoint' ? requested : 'word';
const older = asked.get('office') === 'older';
createRoot(document.getElementById('root')!).render(
  <App officeBridge={{ ...createDemoBridge(host, () => {}, 'basic', older), mode: 'office' }} />,
);
