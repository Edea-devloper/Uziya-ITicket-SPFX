export interface IKeyboardShortcutEvent {
  key: string;
  shiftKey: boolean;
  ctrlKey: boolean;
  altKey: boolean;
  metaKey: boolean;
  repeat: boolean;
}

/** Returns true only for the Ctrl+Shift shortcut used to toggle SharePoint chrome. */
export const isCtrlShiftShortcut = (event: IKeyboardShortcutEvent): boolean => {
  const key: string = event.key.toLowerCase();
  return (
    (key === 'control' || key === 'shift') &&
    event.ctrlKey &&
    event.shiftKey &&
    !event.altKey &&
    !event.metaKey &&
    !event.repeat
  );
};

/** Returns true for the reserved Shift+R keyboard action. */
export const isShiftRShortcut = (event: IKeyboardShortcutEvent): boolean =>
  event.key.toLowerCase() === 'r' &&
  event.shiftKey &&
  !event.ctrlKey &&
  !event.altKey &&
  !event.metaKey &&
  !event.repeat;

