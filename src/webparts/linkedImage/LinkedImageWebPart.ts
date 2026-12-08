import * as React from 'react';
import * as ReactDom from 'react-dom';

import {
  IPropertyPaneConfiguration,
  PropertyPaneDropdown,
  PropertyPaneSlider,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';

import {
  BaseClientSideWebPart
} from '@microsoft/sp-webpart-base';

import {
  SPHttpClient,
  SPHttpClientResponse
} from '@microsoft/sp-http';

import {
  IFilePickerResult,
  PropertyFieldFilePicker
} from '@pnp/spfx-property-controls/lib/PropertyFieldFilePicker';

import LinkedImage from './components/LinkedImage';

import {
  CaptionAlignment,
  CaptionBoxAlignment,
  ImageFit,
  ImageShape,
  ILinkedImageProps,
  LinkedImageAlignment
} from './components/ILinkedImageProps';

type NumericProperty = number | string;

export interface ILinkedImageWebPartProps {
  imageUrl: string;
  filePickerResult?: IFilePickerResult;

  linkUrl: string;
  altText: string;
  tooltip: string;
  openInNewTab: boolean;

  imageWidth: number;
  imageHeight: number;
  imageFit: ImageFit;
  imageShape: ImageShape;
  alignment: LinkedImageAlignment;
  roundedCorners: boolean;
  enableHoverEffect: boolean;

  captionText: string;
  captionFontSize: NumericProperty;
  captionAlignment: CaptionAlignment;
  captionBackgroundColor: string;
  captionBackgroundTransparency: NumericProperty;
  captionTextColor: string;
  captionWidth: NumericProperty;
  captionHeight: NumericProperty;
  captionPaddingTop: NumericProperty;
  captionPaddingRight: NumericProperty;
  captionPaddingBottom: NumericProperty;
  captionPaddingLeft: NumericProperty;
  captionBoxAlignment: CaptionBoxAlignment;
}

export default class LinkedImageWebPart
  extends BaseClientSideWebPart<ILinkedImageWebPartProps> {

  public render(): void {
    const element: React.ReactElement<ILinkedImageProps> =
      React.createElement(
        LinkedImage,
        {
          imageUrl:
            this.properties.imageUrl || '',

          linkUrl:
            this.properties.linkUrl || '',

          altText:
            this.properties.altText || '',

          tooltip:
            this.properties.tooltip || '',

          openInNewTab:
            this.properties.openInNewTab ?? false,

          imageWidth:
            this.properties.imageWidth || 300,

          imageHeight:
            this.properties.imageHeight || 200,

          imageFit:
            this.properties.imageFit || 'cover',

          imageShape:
            this.properties.imageShape || 'standard',

          alignment:
            this.properties.alignment || 'left',

          roundedCorners:
            this.properties.roundedCorners ?? false,

          enableHoverEffect:
            this.properties.enableHoverEffect ?? true,

          captionText:
            this.properties.captionText || '',

          captionFontSize:
            this.getNumericProperty(
              this.properties.captionFontSize,
              18,
              8,
              72
            ),

          captionAlignment:
            this.properties.captionAlignment || 'centre',

          captionBackgroundColor:
            this.getHexColourProperty(
              this.properties.captionBackgroundColor,
              '#ffffff'
            ),

          captionBackgroundTransparency:
            this.getNumericProperty(
              this.properties.captionBackgroundTransparency,
              0,
              0,
              100
            ),

          captionTextColor:
            this.getHexColourProperty(
              this.properties.captionTextColor,
              '#323130'
            ),

          captionWidth:
            this.getNumericProperty(
              this.properties.captionWidth,
              0,
              0,
              2000
            ),

          captionHeight:
            this.getNumericProperty(
              this.properties.captionHeight,
              0,
              0,
              1000
            ),

          captionPaddingTop:
            this.getNumericProperty(
              this.properties.captionPaddingTop,
              14,
              0,
              200
            ),

          captionPaddingRight:
            this.getNumericProperty(
              this.properties.captionPaddingRight,
              16,
              0,
              200
            ),

          captionPaddingBottom:
            this.getNumericProperty(
              this.properties.captionPaddingBottom,
              14,
              0,
              200
            ),

          captionPaddingLeft:
            this.getNumericProperty(
              this.properties.captionPaddingLeft,
              16,
              0,
              200
            ),

          captionBoxAlignment:
            this.properties.captionBoxAlignment || 'centre'
        }
      );

    ReactDom.render(
      element,
      this.domElement
    );
  }

  protected onInit(): Promise<void> {
    if (this.properties.openInNewTab === undefined) {
      this.properties.openInNewTab = false;
    }

    if (this.properties.imageWidth === undefined) {
      this.properties.imageWidth = 300;
    }

    if (this.properties.imageHeight === undefined) {
      this.properties.imageHeight = 200;
    }

    /*
     * Existing instances created before image-fit support
     * continue to default to Cover, matching the current web part.
     */
    if (this.properties.imageFit === undefined) {
      this.properties.imageFit = 'cover';
    }

    if (this.properties.imageShape === undefined) {
      this.properties.imageShape = 'standard';
    }

    if (this.properties.alignment === undefined) {
      this.properties.alignment = 'left';
    }

    if (this.properties.roundedCorners === undefined) {
      this.properties.roundedCorners = false;
    }

    if (
      this.properties.enableHoverEffect === undefined
    ) {
      this.properties.enableHoverEffect = true;
    }

    if (this.properties.captionText === undefined) {
      this.properties.captionText = '';
    }

    if (
      this.properties.captionFontSize === undefined
    ) {
      this.properties.captionFontSize = 18;
    }

    if (
      this.properties.captionAlignment === undefined
    ) {
      this.properties.captionAlignment = 'centre';
    }

    /*
     * The defaults below reproduce the old caption appearance. This is
     * what keeps saved web-part instances backward compatible when the
     * newly introduced properties are absent from their persisted data.
     */
    if (
      this.properties.captionBackgroundColor === undefined
    ) {
      this.properties.captionBackgroundColor = '#ffffff';
    }

    if (
      this.properties.captionBackgroundTransparency === undefined
    ) {
      this.properties.captionBackgroundTransparency = 0;
    }

    if (
      this.properties.captionTextColor === undefined
    ) {
      this.properties.captionTextColor = '#323130';
    }

    if (this.properties.captionWidth === undefined) {
      this.properties.captionWidth = 0;
    }

    if (this.properties.captionHeight === undefined) {
      this.properties.captionHeight = 0;
    }

    if (
      this.properties.captionPaddingTop === undefined
    ) {
      this.properties.captionPaddingTop = 14;
    }

    if (
      this.properties.captionPaddingRight === undefined
    ) {
      this.properties.captionPaddingRight = 16;
    }

    if (
      this.properties.captionPaddingBottom === undefined
    ) {
      this.properties.captionPaddingBottom = 14;
    }

    if (
      this.properties.captionPaddingLeft === undefined
    ) {
      this.properties.captionPaddingLeft = 16;
    }

    if (
      this.properties.captionBoxAlignment === undefined
    ) {
      this.properties.captionBoxAlignment = 'centre';
    }

    return super.onInit();
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(
      this.domElement
    );
  }

  private getNumericProperty(
    value: NumericProperty | undefined,
    fallback: number,
    minimum: number,
    maximum: number
  ): number {
    const parsedValue: number =
      typeof value === 'number'
        ? value
        : Number(value);

    if (!isFinite(parsedValue)) {
      return fallback;
    }

    return Math.min(
      maximum,
      Math.max(minimum, parsedValue)
    );
  }

  private getHexColourProperty(
    value: string | undefined,
    fallback: string
  ): string {
    const candidate: string =
      (value || '').trim();

    return /^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/i
      .test(candidate)
        ? candidate
        : fallback;
  }

  private validateNumber(
    value: string,
    minimum: number,
    maximum: number,
    zeroMeaning?: string
  ): string {
    const candidate: string =
      String(value).trim();

    if (candidate.length === 0) {
      return `Enter a number from ${minimum} to ${maximum}.`;
    }

    const parsedValue: number = Number(candidate);

    if (
      !isFinite(parsedValue) ||
      parsedValue < minimum ||
      parsedValue > maximum
    ) {
      return `Enter a number from ${minimum} to ${maximum}.`;
    }

    if (
      zeroMeaning &&
      parsedValue !== 0 &&
      parsedValue < 1
    ) {
      return `Enter 0 (${zeroMeaning}) or a whole-pixel value.`;
    }

    return '';
  }

  private validateHexColour(
    value: string
  ): string {
    return /^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/i
      .test(String(value).trim())
        ? ''
        : 'Enter a hex colour such as #ffffff or #fff.';
  }

  private async uploadImageToSiteAssets(
    pickerResult: IFilePickerResult
  ): Promise<string> {
    const file: File =
      await pickerResult.downloadFileContent();

    if (!file) {
      throw new Error(
        'The selected upload could not be read.'
      );
    }

    const webUrl: string =
      this.context.pageContext.web.absoluteUrl;

    const currentWebServerRelativeUrl: string =
      this.context.pageContext.web.serverRelativeUrl;

    const webServerRelativeUrl: string =
      currentWebServerRelativeUrl === '/'
        ? ''
        : currentWebServerRelativeUrl;

    const targetFolderServerRelativeUrl: string =
      `${webServerRelativeUrl}/SiteAssets/Linked Images`;

    const escapedTargetFolder: string =
      this.escapeODataValue(
        targetFolderServerRelativeUrl
      );

    const createFolderUrl: string =
      `${webUrl}/_api/web/folders/` +
      `addUsingPath(decodedurl='${escapedTargetFolder}')`;

    const createFolderResponse:
      SPHttpClientResponse =
        await this.context.spHttpClient.post(
          createFolderUrl,
          SPHttpClient.configurations.v1,
          {
            headers: {
              Accept:
                'application/json;odata.metadata=none'
            }
          }
        );

    if (
      !createFolderResponse.ok &&
      createFolderResponse.status !== 409
    ) {
      const folderError: string =
        await createFolderResponse.text();

      const folderAlreadyExists: boolean =
        folderError
          .toLowerCase()
          .indexOf('already exists') !== -1;

      if (!folderAlreadyExists) {
        throw new Error(
          'The Linked Images folder could not be ' +
          `created. ${folderError}`
        );
      }
    }

    const safeFileName: string =
      this.createSafeFileName(
        file.name
      );

    const escapedFolderUrl: string =
      this.escapeODataValue(
        targetFolderServerRelativeUrl
      );

    const escapedFileName: string =
      this.escapeODataValue(
        safeFileName
      );

    const uploadUrl: string =
      `${webUrl}/_api/web/` +
      `getfolderbyserverrelativeurl(` +
      `'${escapedFolderUrl}')/` +
      `files/add(` +
      `overwrite=true,` +
      `url='${escapedFileName}')`;

    const uploadResponse:
      SPHttpClientResponse =
        await this.context.spHttpClient.post(
          uploadUrl,
          SPHttpClient.configurations.v1,
          {
            body: file,
            headers: {
              Accept:
                'application/json;odata.metadata=none'
            }
          }
        );

    if (!uploadResponse.ok) {
      const uploadError: string =
        await uploadResponse.text();

      throw new Error(
        `The image could not be uploaded. ` +
        `${uploadError}`
      );
    }

    const encodedFolderPath: string =
      targetFolderServerRelativeUrl
        .split('/')
        .map(
          (pathPart: string): string =>
            encodeURIComponent(pathPart)
        )
        .join('/');

    const encodedFileName: string =
      encodeURIComponent(
        safeFileName
      );

    return (
      `${window.location.origin}` +
      `${encodedFolderPath}/` +
      `${encodedFileName}`
    );
  }

  private escapeODataValue(
    value: string
  ): string {
    return value.replace(
      /'/g,
      "''"
    );
  }

  private createSafeFileName(
    originalFileName: string
  ): string {
    const cleanedFileName: string =
      originalFileName
        .trim()
        .replace(
          /[~"#%&*:<>?/\\{|}]/g,
          '-'
        )
        .replace(
          /\s+/g,
          ' '
        );

    const lastDotIndex: number =
      cleanedFileName.lastIndexOf('.');

    const baseName: string =
      lastDotIndex > 0
        ? cleanedFileName.substring(
            0,
            lastDotIndex
          )
        : cleanedFileName;

    const extension: string =
      lastDotIndex > 0
        ? cleanedFileName.substring(
            lastDotIndex
          )
        : '';

    const timestamp: string =
      new Date()
        .toISOString()
        .replace(
          /[-:.TZ]/g,
          ''
        );

    return (
      `${baseName}-` +
      `${timestamp}` +
      `${extension}`
    );
  }

  protected getPropertyPaneConfiguration():
    IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description:
              'Configure the linked image. ' +
              'The link opens directly without the ' +
              'SharePoint image lightbox.'
          },

          groups: [
            {
              groupName: 'Image',

              groupFields: [
                PropertyFieldFilePicker(
                  'filePickerResult',
                  {
                    // The PnP FilePicker exposes a conflicting SPFx context type.
                    // eslint-disable-next-line @typescript-eslint/no-explicit-any
                    context: this.context as any,

                    filePickerResult:
                      this.properties.filePickerResult as IFilePickerResult,

                    onPropertyChange:
                      this.onPropertyPaneFieldChanged.bind(this),

                    properties:
                      this.properties,

                    onSave: async (
                      result: IFilePickerResult
                    ): Promise<void> => {
                      this.properties.filePickerResult = result;

                      try {
                        if (result.fileAbsoluteUrl) {
                          this.properties.imageUrl =
                            result.fileAbsoluteUrl;
                        } else {
                          this.properties.imageUrl =
                            await this.uploadImageToSiteAssets(
                              result
                            );
                        }

                        this.render();
                        this.context.propertyPane.refresh();
                      } catch (error: unknown) {
                        const errorMessage: string =
                          error instanceof Error
                            ? error.message
                            : 'An unknown upload error occurred.';

                        console.error(
                          'Linked Image upload failed:',
                          errorMessage
                        );

                        window.alert(
                          'The image could not be ' +
                          'uploaded.\n\n' +
                          errorMessage
                        );
                      }
                    },

                    onChanged: (
                      result: IFilePickerResult
                    ): void => {
                      this.properties.filePickerResult = result;
                    },

                    key: 'linkedImageFilePicker',
                    label: 'Choose image',
                    buttonLabel: 'Browse for image',

                    accepts: [
                      '.jpg',
                      '.jpeg',
                      '.png',
                      '.gif',
                      '.webp',
                      '.svg'
                    ],

                    hideWebSearchTab: true,

                    /*
                     * OneDrive is deliberately hidden because its picker
                     * presentation is unreliable in the current SPFx/PnP
                     * combination.
                     */
                    hideOneDriveTab: true,

                    /*
                     * Local upload remains enabled. Files are saved under:
                     * Site Assets/Linked Images
                     */
                    hideLocalUploadTab: false,
                    includePageLibraries: false
                  }
                ),

                PropertyPaneTextField(
                  'imageUrl',
                  {
                    label: 'Or enter an image URL',
                    description:
                      'Optional: paste an image URL ' +
                      'manually instead of using Browse.'
                  }
                ),

                PropertyPaneTextField(
                  'altText',
                  {
                    label: 'Alternative text',
                    description:
                      'Describe the purpose or content ' +
                      'of the image.'
                  }
                ),

                PropertyPaneTextField(
                  'tooltip',
                  {
                    label: 'Tooltip',
                    description:
                      'Optional text displayed when a ' +
                      'pointer rests over the image.'
                  }
                ),

                PropertyPaneSlider(
                  'imageWidth',
                  {
                    label: 'Image width',
                    min: 40,
                    max: 1600,
                    step: 10,
                    showValue: true
                  }
                ),

                PropertyPaneSlider(
                  'imageHeight',
                  {
                    label: 'Image height',
                    min: 40,
                    max: 1000,
                    step: 10,
                    showValue: true
                  }
                ),

                PropertyPaneDropdown(
                  'imageFit',
                  {
                    label: 'Image fit',
                    options: [
                      {
                        key: 'cover',
                        text: 'Cover - fill and crop'
                      },
                      {
                        key: 'contain',
                        text: 'Contain - show whole image'
                      },
                      {
                        key: 'original',
                        text: 'Original proportions'
                      }
                    ]
                  }
                ),

                PropertyPaneDropdown(
                  'imageShape',
                  {
                    label: 'Image shape',
                    options: [
                      {
                        key: 'standard',
                        text: 'Standard'
                      },
                      {
                        key: 'circle',
                        text: 'Circle'
                      }
                    ]
                  }
                ),

                PropertyPaneDropdown(
                  'alignment',
                  {
                    label: 'Image/card alignment',
                    options: [
                      {
                        key: 'left',
                        text: 'Left'
                      },
                      {
                        key: 'centre',
                        text: 'Centre'
                      },
                      {
                        key: 'right',
                        text: 'Right'
                      }
                    ]
                  }
                ),

                PropertyPaneToggle(
                  'roundedCorners',
                  {
                    label: 'Rounded corners',
                    onText: 'On',
                    offText: 'Off'
                  }
                ),

                PropertyPaneToggle(
                  'enableHoverEffect',
                  {
                    label: 'Hover effect',
                    onText: 'On',
                    offText: 'Off'
                  }
                )
              ]
            },

            {
              groupName: 'Caption appearance',

              groupFields: [
                PropertyPaneTextField(
                  'captionText',
                  {
                    label: 'Caption',
                    description:
                      'Optional text displayed underneath ' +
                      'the image.'
                  }
                ),

                PropertyPaneTextField(
                  'captionFontSize',
                  {
                    label: 'Caption font size (px)',
                    description:
                      'Enter a value from 8 to 72.',
                    onGetErrorMessage: (
                      value: string
                    ): string =>
                      this.validateNumber(
                        value,
                        8,
                        72
                      ),
                    deferredValidationTime: 300
                  }
                ),

                PropertyPaneTextField(
                  'captionTextColor',
                  {
                    label: 'Caption text colour',
                    description:
                      'Enter a hex colour, for example #ffffff.',
                    onGetErrorMessage: (
                      value: string
                    ): string =>
                      this.validateHexColour(value),
                    deferredValidationTime: 300
                  }
                ),

                PropertyPaneTextField(
                  'captionBackgroundColor',
                  {
                    label: 'Caption background colour',
                    description:
                      'Enter a hex colour, for example #05394b.',
                    onGetErrorMessage: (
                      value: string
                    ): string =>
                      this.validateHexColour(value),
                    deferredValidationTime: 300
                  }
                ),

                PropertyPaneSlider(
                  'captionBackgroundTransparency',
                  {
                    label: 'Caption background transparency',
                    min: 0,
                    max: 100,
                    step: 5,
                    showValue: true
                  }
                ),

                PropertyPaneTextField(
                  'captionWidth',
                  {
                    label: 'Caption width (px)',
                    description:
                      'Enter 0 to match the image width, ' +
                      'or enter an independent width.',
                    onGetErrorMessage: (
                      value: string
                    ): string =>
                      this.validateNumber(
                        value,
                        0,
                        2000,
                        'match image width'
                      ),
                    deferredValidationTime: 300
                  }
                ),

                PropertyPaneTextField(
                  'captionHeight',
                  {
                    label: 'Caption height (px)',
                    description:
                      'Enter 0 for automatic height, ' +
                      'or enter an independent height.',
                    onGetErrorMessage: (
                      value: string
                    ): string =>
                      this.validateNumber(
                        value,
                        0,
                        1000,
                        'automatic height'
                      ),
                    deferredValidationTime: 300
                  }
                ),

                PropertyPaneTextField(
                  'captionPaddingTop',
                  {
                    label: 'Caption padding - top (px)',
                    onGetErrorMessage: (
                      value: string
                    ): string =>
                      this.validateNumber(value, 0, 200),
                    deferredValidationTime: 300
                  }
                ),

                PropertyPaneTextField(
                  'captionPaddingRight',
                  {
                    label: 'Caption padding - right (px)',
                    onGetErrorMessage: (
                      value: string
                    ): string =>
                      this.validateNumber(value, 0, 200),
                    deferredValidationTime: 300
                  }
                ),

                PropertyPaneTextField(
                  'captionPaddingBottom',
                  {
                    label: 'Caption padding - bottom (px)',
                    onGetErrorMessage: (
                      value: string
                    ): string =>
                      this.validateNumber(value, 0, 200),
                    deferredValidationTime: 300
                  }
                ),

                PropertyPaneTextField(
                  'captionPaddingLeft',
                  {
                    label: 'Caption padding - left (px)',
                    onGetErrorMessage: (
                      value: string
                    ): string =>
                      this.validateNumber(value, 0, 200),
                    deferredValidationTime: 300
                  }
                ),

                PropertyPaneDropdown(
                  'captionBoxAlignment',
                  {
                    label: 'Caption box horizontal alignment',
                    options: [
                      {
                        key: 'left',
                        text: 'Left'
                      },
                      {
                        key: 'centre',
                        text: 'Centre'
                      },
                      {
                        key: 'right',
                        text: 'Right'
                      }
                    ]
                  }
                ),

                PropertyPaneDropdown(
                  'captionAlignment',
                  {
                    label: 'Caption text alignment',
                    options: [
                      {
                        key: 'left',
                        text: 'Left'
                      },
                      {
                        key: 'centre',
                        text: 'Centre'
                      },
                      {
                        key: 'right',
                        text: 'Right'
                      }
                    ]
                  }
                )
              ]
            },

            {
              groupName: 'Link',

              groupFields: [
                PropertyPaneTextField(
                  'linkUrl',
                  {
                    label: 'Destination URL',
                    description:
                      'Enter the page, document or ' +
                      'website that should open.'
                  }
                ),

                PropertyPaneToggle(
                  'openInNewTab',
                  {
                    label: 'Open in a new tab',
                    onText: 'Yes',
                    offText: 'No'
                  }
                )
              ]
            }
          ]
        }
      ]
    };
  }
}
