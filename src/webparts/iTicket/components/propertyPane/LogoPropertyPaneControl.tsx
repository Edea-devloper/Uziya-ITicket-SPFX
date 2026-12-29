import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { FilePicker } from '@pnp/spfx-controls-react/lib/controls/filePicker/FilePicker';
import { IFilePickerResult } from '@pnp/spfx-controls-react/lib/controls/filePicker/FilePicker.types';
import { Label } from '@fluentui/react/lib/Label';
import { DefaultButton } from '@fluentui/react/lib/Button';

export interface ILogoPropertyPaneControlProps {
  label?: string;
  valueUrl?: string;
  context: WebPartContext;
  onChanged: (newUrl: string) => void;
}

/** Administrator control that saves the selected portal logo URL. */
export const LogoPropertyPaneControl: React.FC<ILogoPropertyPaneControlProps> = ({
  label = 'Sidebar Logo',
  valueUrl,
  context,
  onChanged
}: ILogoPropertyPaneControlProps): React.ReactElement => {
  const handleSave = (files: IFilePickerResult[]): void => {
    if (files && files.length > 0) {
      const fileResult = files[0];
      if (fileResult.fileAbsoluteUrl) {
        onChanged(fileResult.fileAbsoluteUrl);
      } else if (fileResult.downloadFileContent) {
        // Handle local file uploads by converting them to a base64 Data URL
        fileResult.downloadFileContent().then((file: any) => {
          const reader = new FileReader();
          reader.onload = () => {
            onChanged(reader.result as string);
          };
          reader.readAsDataURL(file);
        }).catch((e: any) => {
          console.error("Error reading local file for logo:", e);
        });
      }
    }
  };

  return (
    <div style={{ marginBottom: '8px' }}>
      <Label>{label}</Label>
      {valueUrl && (
        <div style={{ marginBottom: '8px' }}>
          <img src={valueUrl} alt="Current logo" style={{ maxWidth: '100%', maxHeight: '60px', display: 'block', marginBottom: '6px' }} />
        </div>
      )}
      <FilePicker
        buttonLabel={valueUrl ? 'Change logo' : 'Select logo'}
        accepts={['.gif', '.jpg', '.jpeg', '.png', '.svg', '.webp']}
        context={context as never}
        onSave={handleSave}
      />
      {valueUrl && (
        <DefaultButton
          text="Remove logo"
          styles={{ root: { marginTop: '8px' } }}
          onClick={(): void => onChanged('')}
        />
      )}
    </div>
  );
};

export default LogoPropertyPaneControl;
