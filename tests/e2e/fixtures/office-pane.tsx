import { createRoot } from 'react-dom/client';
import App from '../../../src/App';
import { createDemoBridge } from '../../../src/office/demo';
import type { HostKind } from '../../../src/core/types';
import { keptInPage } from './kept-in-page';
import '../../../src/styles.css';

// Renders the workbench the way an Office host does, so e2e tests measure the real task-pane CSS.
const asked = new URLSearchParams(location.search);
const requested = asked.get('host');
const host: HostKind = requested === 'excel' || requested === 'powerpoint' ? requested : 'word';
const older = asked.get('office') === 'older';
const bridge = createDemoBridge(host, () => {}, 'basic', older);
// ?file=Report.docx is an installed copy beside that file, which keeps its conversations.
const name = asked.get('file');
const installed = name && {
  file: async () => ({ name, place: `/Users/ann/${name}` }),
  kept: keptInPage(),
};
createRoot(document.getElementById('root')!).render(
  <App officeBridge={{ ...bridge, mode: 'office', ...installed }} />,
);
