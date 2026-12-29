import * as React from 'react';

export interface IToastProps {
  message: string;
  visible: boolean;
}

/** Shows transient success or error feedback after an application action. */
export const Toast: React.FC<IToastProps> = ({ message, visible }: IToastProps): React.ReactElement => {
  return (
    <div className={`toast toast-prominent ${visible ? 'show' : ''}`} id="toast" role="status" aria-live="polite" aria-atomic="true">
      <span className="t-ic">
        <i className="fa-solid fa-circle-check" />
      </span>
      <span className="toast-copy">
        <strong className="toast-title">Success</strong>
        <span className="toast-message" id="toastMsg">{message}</span>
      </span>
    </div>
  );
};

export default Toast;
