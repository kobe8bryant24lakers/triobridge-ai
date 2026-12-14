import { useState, type ComponentProps } from 'react';
import type { MaterialLibrary } from '../../src/components/MaterialsPicker';
import { PresentationWorkspace } from '../../src/components/PresentationWorkspace';
import type { MaterialContext } from '../../src/presentation/types';

type Props = ComponentProps<typeof PresentationWorkspace>;

/** The PowerPoint workspace with the pane's files kept here, as the assistant keeps them. */
export function Workspace(
  props: Omit<Props, 'context' | 'onContextChange' | 'library' | 'onLibraryChange' | 'usePro'> & {
    usePro?: boolean;
  },
) {
  const [context, setContext] = useState<MaterialContext>({ materials: [], includeImages: false });
  const [library, setLibrary] = useState<MaterialLibrary>({ materials: [], issues: [] });
  return (
    <PresentationWorkspace
      {...props}
      context={context}
      onContextChange={setContext}
      library={library}
      onLibraryChange={setLibrary}
      usePro={props.usePro ?? false}
    />
  );
}
