import * as React from 'react';
import { createPortal } from 'react-dom';
import { FocusTrapZone, Spinner, SpinnerSize } from '@fluentui/react';

export interface IFullScreenLoaderProps {
  isOpen: boolean;
  label: string;
}

/** Blocks interactions and identifies the data operation currently being saved. */
const FullScreenLoader: React.FC<IFullScreenLoaderProps> = ({ isOpen, label }): React.ReactPortal | null => {
  if (!isOpen) return null;

  // A fixed portal overlays the page without changing its layout or scrollbars.
  return createPortal(
    <FocusTrapZone>
      <div
        tabIndex={-1}
        role="status"
        aria-label={label}
        aria-live="polite"
        aria-busy="true"
        onKeyDown={(event): void => {
          if (event.key !== 'Tab') event.preventDefault();
          event.stopPropagation();
        }}
        style={{
          position: 'fixed',
          inset: 0,
          zIndex: 2147483647,
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          background: 'rgba(255, 255, 255, 0.4)',
          cursor: 'wait',
          outline: 'none'
        }}
      >
        <Spinner size={SpinnerSize.large} />
      </div>
    </FocusTrapZone>,
    document.body
  );
};

export default FullScreenLoader;
