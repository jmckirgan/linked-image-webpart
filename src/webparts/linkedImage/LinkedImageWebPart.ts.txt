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
  ImageFit,
  ImageShape,
  ILinkedImageProps,
  LinkedImageAlignment
} from './components/ILinkedImageProps';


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
  captionFontSize: number;
  captionAlignment: CaptionAlignment;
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
            this.properties.captionFontSize || 18,

          captionAlignment:
            this.properties.captionAlignment || 'centre'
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
     * will default to Cover. Change this to 'original' if
     * you want historical instances to retain their former
     * proportional-height behaviour automatically.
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

    return super.onInit();
  }


  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(
      this.domElement
    );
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
                    /*
                     * The PnP control currently exposes a
                     * conflicting SPFx context type.
                     */
                   // PnP FilePicker currently exposes a conflicting SPFx context type.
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

                      this.properties
                        .filePickerResult =
                          result;

                      try {
                        if (
                          result.fileAbsoluteUrl
                        ) {
                          this.properties.imageUrl =
                            result.fileAbsoluteUrl;
                        } else {
                          this.properties.imageUrl =
                            await this
                              .uploadImageToSiteAssets(
                                result
                              );
                        }

                        this.render();

                        this.context
                          .propertyPane
                          .refresh();

                      } catch (
                        error: unknown
                      ) {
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
                      this.properties
                        .filePickerResult =
                          result;
                    },

                    key:
                      'linkedImageFilePicker',

                    label:
                      'Choose image',

                    buttonLabel:
                      'Browse for image',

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
                     * OneDrive is deliberately hidden because
                     * its picker presentation is unreliable
                     * in the current SPFx/PnP combination.
                     */
                    hideOneDriveTab: true,

                    /*
                     * Local upload is enabled. The selected
                     * file is saved under:
                     *
                     * Site Assets/Linked Images
                     */
                    hideLocalUploadTab: false,

                    includePageLibraries: false
                  }
                ),


                PropertyPaneTextField(
                  'imageUrl',
                  {
                    label:
                      'Or enter an image URL',

                    description:
                      'Optional: paste an image URL ' +
                      'manually instead of using Browse.'
                  }
                ),


                PropertyPaneTextField(
                  'altText',
                  {
                    label:
                      'Alternative text',

                    description:
                      'Describe the purpose or content ' +
                      'of the image.'
                  }
                ),


                PropertyPaneTextField(
                  'captionText',
                  {
                    label:
                      'Caption',

                    description:
                      'Optional text displayed underneath ' +
                      'the image.'
                  }
                ),


                PropertyPaneSlider(
                  'captionFontSize',
                  {
                    label:
                      'Caption font size',

                    min: 12,
                    max: 36,
                    step: 1,
                    showValue: true
                  }
                ),


                PropertyPaneDropdown(
                  'captionAlignment',
                  {
                    label:
                      'Caption alignment',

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


                PropertyPaneTextField(
                  'tooltip',
                  {
                    label:
                      'Tooltip',

                    description:
                      'Optional text displayed when a ' +
                      'pointer rests over the image.'
                  }
                ),


                PropertyPaneSlider(
                  'imageWidth',
                  {
                    label:
                      'Image width',

                    min: 40,
                    max: 1600,
                    step: 10,
                    showValue: true
                  }
                ),


                PropertyPaneSlider(
                  'imageHeight',
                  {
                    label:
                      'Image height',

                    min: 40,
                    max: 1000,
                    step: 10,
                    showValue: true
                  }
                ),


                PropertyPaneDropdown(
                  'imageFit',
                  {
                    label:
                      'Image fit',

                    options: [
                      {
                        key: 'cover',
                        text:
                          'Cover - fill and crop'
                      },
                      {
                        key: 'contain',
                        text:
                          'Contain - show whole image'
                      },
                      {
                        key: 'original',
                        text:
                          'Original proportions'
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
                    label:
                      'Alignment',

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
                    label:
                      'Rounded corners',

                    onText:
                      'On',

                    offText:
                      'Off'
                  }
                ),


                PropertyPaneToggle(
                  'enableHoverEffect',
                  {
                    label:
                      'Hover effect',

                    onText:
                      'On',

                    offText:
                      'Off'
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
                    label:
                      'Destination URL',

                    description:
                      'Enter the page, document or ' +
                      'website that should open.'
                  }
                ),


                PropertyPaneToggle(
                  'openInNewTab',
                  {
                    label:
                      'Open in a new tab',

                    onText:
                      'Yes',

                    offText:
                      'No'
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