import * as React from 'react';
import * as ReactDom from 'react-dom';

import { DisplayMode } from '@microsoft/sp-core-library';

import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

import {
  IPropertyPaneConfiguration,
  IPropertyPaneCustomFieldProps,
  IPropertyPaneField,
  PropertyPaneButton,
  PropertyPaneButtonType,
  PropertyPaneDropdown,
  PropertyPaneFieldType,
  PropertyPaneLabel,
  PropertyPaneSlider,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';

import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import {
  IFilePickerResult,
  PropertyFieldFilePicker
} from '@pnp/spfx-property-controls/lib/PropertyFieldFilePicker';

import LinkedImageGallery from './components/LinkedImageGallery';

import {
  ILinkedImageGalleryAppearance,
  ILinkedImageGalleryItem,
  LinkedImageGalleryAlignment,
  LinkedImageGalleryImageFit,
  LinkedImageGalleryImageShape
} from './components/ILinkedImageGalleryItem';

import { ILinkedImageGalleryProps } from './components/ILinkedImageGalleryProps';

export interface ILinkedImageGalleryWebPartProps {
  items: ILinkedImageGalleryItem[];
  selectedItemId: string;

  horizontalGap: number;
  verticalGap: number;
  imagesPerRow: number;
  responsive: boolean;
  galleryAlignment: LinkedImageGalleryAlignment;

  defaultImageWidth: number;
  defaultImageHeight: number;
  defaultImageFit: LinkedImageGalleryImageFit;
  defaultImageShape: LinkedImageGalleryImageShape;
  defaultCardAlignment: LinkedImageGalleryAlignment;
  defaultRoundedCorners: boolean;
  defaultEnableHoverEffect: boolean;

  defaultCaptionFontSize: number | string;
  defaultCaptionTextColor: string;
  defaultCaptionBackgroundColor: string;
  defaultCaptionBackgroundTransparency: number;
  defaultCaptionCornerRadius: number | string;
  defaultCaptionRoundTopCorners: boolean;
  defaultCaptionRoundBottomCorners: boolean;
  defaultCaptionWidth: number;
  defaultCaptionHeight: number;
  defaultCaptionPaddingTop: number;
  defaultCaptionPaddingRight: number;
  defaultCaptionPaddingBottom: number;
  defaultCaptionPaddingLeft: number;
  defaultCaptionBoxAlignment: LinkedImageGalleryAlignment;
  defaultCaptionTextAlignment: LinkedImageGalleryAlignment;
  defaultCaptionHoverTextColor: string;
  defaultCaptionHoverBackgroundColor: string;

  editorFilePickerResult?: IFilePickerResult;
  editorImageUrl: string;
  editorLinkUrl: string;
  editorAltText: string;
  editorTooltip: string;
  editorOpenInNewTab: boolean;
  editorCaptionText: string;
  editorOverrideAppearance: boolean;

  editorImageWidth: string;
  editorImageHeight: string;
  editorImageFit: LinkedImageGalleryImageFit;
  editorImageShape: LinkedImageGalleryImageShape;
  editorCardAlignment: LinkedImageGalleryAlignment;
  editorRoundedCorners: boolean;
  editorEnableHoverEffect: boolean;

  editorCaptionFontSize: string;
  editorCaptionTextColor: string;
  editorCaptionBackgroundColor: string;
  editorCaptionBackgroundTransparency: number;
  editorCaptionCornerRadius: string;
  editorCaptionRoundTopCorners: boolean;
  editorCaptionRoundBottomCorners: boolean;
  editorCaptionWidth: string;
  editorCaptionHeight: string;
  editorCaptionPaddingTop: string;
  editorCaptionPaddingRight: string;
  editorCaptionPaddingBottom: string;
  editorCaptionPaddingLeft: string;
  editorCaptionBoxAlignment: LinkedImageGalleryAlignment;
  editorCaptionTextAlignment: LinkedImageGalleryAlignment;
  editorCaptionHoverTextColor: string;
  editorCaptionHoverBackgroundColor: string;
}

type PropertyPaneView = 'gallery' | 'image';

export default class LinkedImageGalleryWebPart extends BaseClientSideWebPart<ILinkedImageGalleryWebPartProps> {
  private propertyPaneView: PropertyPaneView = 'gallery';

  public render(): void {
    const element: React.ReactElement<ILinkedImageGalleryProps> =
      React.createElement(LinkedImageGallery, {
        items: this.properties.items || [],
        defaults: this.getGalleryDefaults(),
        horizontalGap: this.parseNumber(
          this.properties.horizontalGap,
          24,
          0,
          200
        ),
        verticalGap: this.parseNumber(this.properties.verticalGap, 30, 0, 200),
        imagesPerRow: this.parseNumber(this.properties.imagesPerRow, 4, 1, 12),
        responsive: this.properties.responsive !== false,
        galleryAlignment: this.properties.galleryAlignment || 'centre',
        isEditMode: this.displayMode === DisplayMode.Edit,
        onAddImage: this.addImage,
        onOpenGallerySettings: this.openGallerySettings,
        onEditImage: this.selectImage,
        onDuplicateImage: this.duplicateImage,
        onDeleteImage: this.deleteImage,
        onMoveImage: this.moveImage
      });

    ReactDom.render(element, this.domElement);
  }

  protected async onInit(): Promise<void> {
    await super.onInit();

    this.applyPropertyDefaults();

    const defaults: ILinkedImageGalleryAppearance = this.getGalleryDefaults();

    this.properties.items = Array.isArray(this.properties.items)
      ? this.properties.items.map(
          (item: ILinkedImageGalleryItem): ILinkedImageGalleryItem =>
            this.normaliseItem(item, defaults)
        )
      : [];

    if (
      !this.properties.selectedItemId ||
      !this.properties.items.some(
        (item: ILinkedImageGalleryItem): boolean =>
          item.id === this.properties.selectedItemId
      )
    ) {
      this.properties.selectedItemId =
        this.properties.items.length > 0 ? this.properties.items[0].id : '';
    }

    this.loadEditorFromSelectedItem();
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected onPropertyPaneFieldChanged(
    propertyPath: string,
    oldValue: unknown,
    newValue: unknown
  ): void {
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);

    if (propertyPath === 'selectedItemId') {
      this.loadEditorFromSelectedItem();
      this.render();
      this.context.propertyPane.refresh();
      return;
    }

    if (propertyPath.indexOf('editor') === 0) {
      this.updateSelectedItemFromEditor();
      this.render();

      if (propertyPath === 'editorOverrideAppearance') {
        this.context.propertyPane.refresh();
      }

      return;
    }

    this.render();
  }

  private applyPropertyDefaults(): void {
    this.properties.items = Array.isArray(this.properties.items)
      ? this.properties.items
      : [];
    this.properties.selectedItemId = this.properties.selectedItemId || '';

    this.properties.horizontalGap = this.properties.horizontalGap ?? 24;
    this.properties.verticalGap = this.properties.verticalGap ?? 30;
    this.properties.imagesPerRow = this.properties.imagesPerRow ?? 4;
    this.properties.responsive = this.properties.responsive ?? true;
    this.properties.galleryAlignment =
      this.properties.galleryAlignment || 'centre';

    this.properties.defaultImageWidth =
      this.properties.defaultImageWidth ?? 150;
    this.properties.defaultImageHeight =
      this.properties.defaultImageHeight ?? 90;
    this.properties.defaultImageFit =
      this.properties.defaultImageFit || 'cover';
    this.properties.defaultImageShape =
      this.properties.defaultImageShape || 'standard';
    this.properties.defaultCardAlignment =
      this.properties.defaultCardAlignment || 'centre';
    this.properties.defaultRoundedCorners =
      this.properties.defaultRoundedCorners ?? false;
    this.properties.defaultEnableHoverEffect =
      this.properties.defaultEnableHoverEffect ?? true;

    this.properties.defaultCaptionFontSize =
      this.properties.defaultCaptionFontSize ?? '14';
    this.properties.defaultCaptionTextColor =
      this.properties.defaultCaptionTextColor || '#323130';
    this.properties.defaultCaptionBackgroundColor =
      this.properties.defaultCaptionBackgroundColor || '#FFFFFF';
    this.properties.defaultCaptionBackgroundTransparency =
      this.properties.defaultCaptionBackgroundTransparency ?? 0;
    this.properties.defaultCaptionCornerRadius =
      this.properties.defaultCaptionCornerRadius ?? '0';
    this.properties.defaultCaptionRoundTopCorners =
      this.properties.defaultCaptionRoundTopCorners ?? true;
    this.properties.defaultCaptionRoundBottomCorners =
      this.properties.defaultCaptionRoundBottomCorners ?? true;
    this.properties.defaultCaptionWidth =
      this.properties.defaultCaptionWidth ?? 0;
    this.properties.defaultCaptionHeight =
      this.properties.defaultCaptionHeight ?? 0;
    this.properties.defaultCaptionPaddingTop =
      this.properties.defaultCaptionPaddingTop ?? 14;
    this.properties.defaultCaptionPaddingRight =
      this.properties.defaultCaptionPaddingRight ?? 16;
    this.properties.defaultCaptionPaddingBottom =
      this.properties.defaultCaptionPaddingBottom ?? 14;
    this.properties.defaultCaptionPaddingLeft =
      this.properties.defaultCaptionPaddingLeft ?? 16;
    this.properties.defaultCaptionBoxAlignment =
      this.properties.defaultCaptionBoxAlignment || 'centre';
    this.properties.defaultCaptionTextAlignment =
      this.properties.defaultCaptionTextAlignment || 'centre';
    this.properties.defaultCaptionHoverTextColor =
      this.properties.defaultCaptionHoverTextColor || '#FFFFFF';
    this.properties.defaultCaptionHoverBackgroundColor =
      this.properties.defaultCaptionHoverBackgroundColor || '#323130';
  }

  private getGalleryDefaults(): ILinkedImageGalleryAppearance {
    return {
      imageWidth: this.parseNumber(
        this.properties.defaultImageWidth,
        150,
        40,
        2000
      ),
      imageHeight: this.parseNumber(
        this.properties.defaultImageHeight,
        90,
        40,
        1400
      ),
      imageFit: this.properties.defaultImageFit || 'cover',
      imageShape: this.properties.defaultImageShape || 'standard',
      cardAlignment: this.properties.defaultCardAlignment || 'centre',
      roundedCorners: this.properties.defaultRoundedCorners === true,
      enableHoverEffect: this.properties.defaultEnableHoverEffect !== false,

      captionFontSize: this.parseNumber(
        this.properties.defaultCaptionFontSize,
        14,
        8,
        96
      ),
      captionTextColor: this.properties.defaultCaptionTextColor || '#323130',
      captionBackgroundColor:
        this.properties.defaultCaptionBackgroundColor || '#FFFFFF',
      captionBackgroundTransparency: this.parseNumber(
        this.properties.defaultCaptionBackgroundTransparency,
        0,
        0,
        100
      ),
      captionCornerRadius: this.parseNumber(
        this.properties.defaultCaptionCornerRadius,
        0,
        0,
        30
      ),
      captionRoundTopCorners:
        this.properties.defaultCaptionRoundTopCorners !== false,
      captionRoundBottomCorners:
        this.properties.defaultCaptionRoundBottomCorners !== false,
      captionWidth: this.parseNumber(
        this.properties.defaultCaptionWidth,
        0,
        0,
        2000
      ),
      captionHeight: this.parseNumber(
        this.properties.defaultCaptionHeight,
        0,
        0,
        1000
      ),
      captionPaddingTop: this.parseNumber(
        this.properties.defaultCaptionPaddingTop,
        14,
        0,
        200
      ),
      captionPaddingRight: this.parseNumber(
        this.properties.defaultCaptionPaddingRight,
        16,
        0,
        200
      ),
      captionPaddingBottom: this.parseNumber(
        this.properties.defaultCaptionPaddingBottom,
        14,
        0,
        200
      ),
      captionPaddingLeft: this.parseNumber(
        this.properties.defaultCaptionPaddingLeft,
        16,
        0,
        200
      ),
      captionBoxAlignment:
        this.properties.defaultCaptionBoxAlignment || 'centre',
      captionTextAlignment:
        this.properties.defaultCaptionTextAlignment || 'centre',
      captionHoverTextColor:
        this.properties.defaultCaptionHoverTextColor || '#FFFFFF',
      captionHoverBackgroundColor:
        this.properties.defaultCaptionHoverBackgroundColor || '#323130'
    };
  }

  private normaliseItem(
    item: ILinkedImageGalleryItem,
    defaults: ILinkedImageGalleryAppearance
  ): ILinkedImageGalleryItem {
    return {
      id: item.id || this.createId(),
      imageUrl: item.imageUrl || '',
      linkUrl: item.linkUrl || '',
      altText: item.altText || '',
      tooltip: item.tooltip || '',
      openInNewTab: item.openInNewTab === true,
      captionText: item.captionText || '',
      overrideAppearance: item.overrideAppearance === true,

      imageWidth: this.parseNumber(
        item.imageWidth,
        defaults.imageWidth,
        40,
        2000
      ),
      imageHeight: this.parseNumber(
        item.imageHeight,
        defaults.imageHeight,
        40,
        1400
      ),
      imageFit: item.imageFit || defaults.imageFit,
      imageShape: item.imageShape || defaults.imageShape,
      cardAlignment: item.cardAlignment || defaults.cardAlignment,
      roundedCorners: item.roundedCorners ?? defaults.roundedCorners,
      enableHoverEffect: item.enableHoverEffect ?? defaults.enableHoverEffect,

      captionFontSize: this.parseNumber(
        item.captionFontSize,
        defaults.captionFontSize,
        8,
        96
      ),
      captionTextColor: item.captionTextColor || defaults.captionTextColor,
      captionBackgroundColor:
        item.captionBackgroundColor || defaults.captionBackgroundColor,
      captionBackgroundTransparency: this.parseNumber(
        item.captionBackgroundTransparency,
        defaults.captionBackgroundTransparency,
        0,
        100
      ),
      captionCornerRadius: this.parseNumber(
        item.captionCornerRadius,
        defaults.captionCornerRadius,
        0,
        30
      ),
      captionRoundTopCorners:
        item.captionRoundTopCorners ?? defaults.captionRoundTopCorners,
      captionRoundBottomCorners:
        item.captionRoundBottomCorners ?? defaults.captionRoundBottomCorners,
      captionWidth: this.parseNumber(
        item.captionWidth,
        defaults.captionWidth,
        0,
        2000
      ),
      captionHeight: this.parseNumber(
        item.captionHeight,
        defaults.captionHeight,
        0,
        1000
      ),
      captionPaddingTop: this.parseNumber(
        item.captionPaddingTop,
        defaults.captionPaddingTop,
        0,
        200
      ),
      captionPaddingRight: this.parseNumber(
        item.captionPaddingRight,
        defaults.captionPaddingRight,
        0,
        200
      ),
      captionPaddingBottom: this.parseNumber(
        item.captionPaddingBottom,
        defaults.captionPaddingBottom,
        0,
        200
      ),
      captionPaddingLeft: this.parseNumber(
        item.captionPaddingLeft,
        defaults.captionPaddingLeft,
        0,
        200
      ),
      captionBoxAlignment:
        item.captionBoxAlignment || defaults.captionBoxAlignment,
      captionTextAlignment:
        item.captionTextAlignment || defaults.captionTextAlignment,
      captionHoverTextColor:
        item.captionHoverTextColor || defaults.captionHoverTextColor,
      captionHoverBackgroundColor:
        item.captionHoverBackgroundColor || defaults.captionHoverBackgroundColor
    };
  }

  private createItem(): ILinkedImageGalleryItem {
    const defaults: ILinkedImageGalleryAppearance = this.getGalleryDefaults();

    return {
      id: this.createId(),
      imageUrl: '',
      linkUrl: '',
      altText: '',
      tooltip: '',
      openInNewTab: false,
      captionText: '',
      overrideAppearance: false,
      ...defaults
    };
  }

  private createId(): string {
    return `linked-image-${Date.now()}-` + Math.random().toString(16).slice(2);
  }

  private parseNumber(
    value: number | string | undefined,
    fallback: number,
    minimum: number,
    maximum: number
  ): number {
    const parsed: number = typeof value === 'number' ? value : Number(value);

    if (!Number.isFinite(parsed)) {
      return fallback;
    }

    return Math.min(maximum, Math.max(minimum, parsed));
  }

  private getSelectedItem(): ILinkedImageGalleryItem | undefined {
    return (this.properties.items || []).find(
      (item: ILinkedImageGalleryItem): boolean =>
        item.id === this.properties.selectedItemId
    );
  }

  private loadEditorFromSelectedItem(): void {
    const item: ILinkedImageGalleryItem | undefined = this.getSelectedItem();

    this.properties.editorFilePickerResult = undefined;

    if (!item) {
      this.properties.editorImageUrl = '';
      this.properties.editorLinkUrl = '';
      this.properties.editorAltText = '';
      this.properties.editorTooltip = '';
      this.properties.editorOpenInNewTab = false;
      this.properties.editorCaptionText = '';
      this.properties.editorOverrideAppearance = false;
      return;
    }

    this.properties.editorImageUrl = item.imageUrl;
    this.properties.editorLinkUrl = item.linkUrl;
    this.properties.editorAltText = item.altText;
    this.properties.editorTooltip = item.tooltip;
    this.properties.editorOpenInNewTab = item.openInNewTab;
    this.properties.editorCaptionText = item.captionText;
    this.properties.editorOverrideAppearance = item.overrideAppearance;

    this.properties.editorImageWidth = `${item.imageWidth}`;
    this.properties.editorImageHeight = `${item.imageHeight}`;
    this.properties.editorImageFit = item.imageFit;
    this.properties.editorImageShape = item.imageShape;
    this.properties.editorCardAlignment = item.cardAlignment;
    this.properties.editorRoundedCorners = item.roundedCorners;
    this.properties.editorEnableHoverEffect = item.enableHoverEffect;

    this.properties.editorCaptionFontSize = `${item.captionFontSize}`;
    this.properties.editorCaptionTextColor = item.captionTextColor;
    this.properties.editorCaptionBackgroundColor = item.captionBackgroundColor;
    this.properties.editorCaptionBackgroundTransparency =
      item.captionBackgroundTransparency;
    this.properties.editorCaptionCornerRadius = `${item.captionCornerRadius}`;
    this.properties.editorCaptionRoundTopCorners =
      item.captionRoundTopCorners;
    this.properties.editorCaptionRoundBottomCorners =
      item.captionRoundBottomCorners;
    this.properties.editorCaptionWidth = `${item.captionWidth}`;
    this.properties.editorCaptionHeight = `${item.captionHeight}`;
    this.properties.editorCaptionPaddingTop = `${item.captionPaddingTop}`;
    this.properties.editorCaptionPaddingRight = `${item.captionPaddingRight}`;
    this.properties.editorCaptionPaddingBottom = `${item.captionPaddingBottom}`;
    this.properties.editorCaptionPaddingLeft = `${item.captionPaddingLeft}`;
    this.properties.editorCaptionBoxAlignment = item.captionBoxAlignment;
    this.properties.editorCaptionTextAlignment = item.captionTextAlignment;
    this.properties.editorCaptionHoverTextColor = item.captionHoverTextColor;
    this.properties.editorCaptionHoverBackgroundColor =
      item.captionHoverBackgroundColor;
  }

  private updateSelectedItemFromEditor(): void {
    const selectedItem: ILinkedImageGalleryItem | undefined =
      this.getSelectedItem();

    if (!selectedItem) {
      return;
    }

    const updatedItem: ILinkedImageGalleryItem = {
      ...selectedItem,
      imageUrl: this.properties.editorImageUrl || '',
      linkUrl: this.properties.editorLinkUrl || '',
      altText: this.properties.editorAltText || '',
      tooltip: this.properties.editorTooltip || '',
      openInNewTab: this.properties.editorOpenInNewTab === true,
      captionText: this.properties.editorCaptionText || '',
      overrideAppearance: this.properties.editorOverrideAppearance === true,

      imageWidth: this.parseNumber(
        this.properties.editorImageWidth,
        selectedItem.imageWidth,
        40,
        2000
      ),
      imageHeight: this.parseNumber(
        this.properties.editorImageHeight,
        selectedItem.imageHeight,
        40,
        1400
      ),
      imageFit: this.properties.editorImageFit || selectedItem.imageFit,
      imageShape: this.properties.editorImageShape || selectedItem.imageShape,
      cardAlignment:
        this.properties.editorCardAlignment || selectedItem.cardAlignment,
      roundedCorners: this.properties.editorRoundedCorners === true,
      enableHoverEffect: this.properties.editorEnableHoverEffect !== false,

      captionFontSize: this.parseNumber(
        this.properties.editorCaptionFontSize,
        selectedItem.captionFontSize,
        8,
        96
      ),
      captionTextColor:
        this.properties.editorCaptionTextColor || selectedItem.captionTextColor,
      captionBackgroundColor:
        this.properties.editorCaptionBackgroundColor ||
        selectedItem.captionBackgroundColor,
      captionBackgroundTransparency: this.parseNumber(
        this.properties.editorCaptionBackgroundTransparency,
        selectedItem.captionBackgroundTransparency,
        0,
        100
      ),
      captionCornerRadius: this.parseNumber(
        this.properties.editorCaptionCornerRadius,
        selectedItem.captionCornerRadius,
        0,
        30
      ),
      captionRoundTopCorners:
        this.properties.editorCaptionRoundTopCorners !== false,
      captionRoundBottomCorners:
        this.properties.editorCaptionRoundBottomCorners !== false,
      captionWidth: this.parseNumber(
        this.properties.editorCaptionWidth,
        selectedItem.captionWidth,
        0,
        2000
      ),
      captionHeight: this.parseNumber(
        this.properties.editorCaptionHeight,
        selectedItem.captionHeight,
        0,
        1000
      ),
      captionPaddingTop: this.parseNumber(
        this.properties.editorCaptionPaddingTop,
        selectedItem.captionPaddingTop,
        0,
        200
      ),
      captionPaddingRight: this.parseNumber(
        this.properties.editorCaptionPaddingRight,
        selectedItem.captionPaddingRight,
        0,
        200
      ),
      captionPaddingBottom: this.parseNumber(
        this.properties.editorCaptionPaddingBottom,
        selectedItem.captionPaddingBottom,
        0,
        200
      ),
      captionPaddingLeft: this.parseNumber(
        this.properties.editorCaptionPaddingLeft,
        selectedItem.captionPaddingLeft,
        0,
        200
      ),
      captionBoxAlignment:
        this.properties.editorCaptionBoxAlignment ||
        selectedItem.captionBoxAlignment,
      captionTextAlignment:
        this.properties.editorCaptionTextAlignment ||
        selectedItem.captionTextAlignment,
      captionHoverTextColor:
        this.properties.editorCaptionHoverTextColor ||
        selectedItem.captionHoverTextColor,
      captionHoverBackgroundColor:
        this.properties.editorCaptionHoverBackgroundColor ||
        selectedItem.captionHoverBackgroundColor
    };

    this.properties.items = this.properties.items.map(
      (item: ILinkedImageGalleryItem): ILinkedImageGalleryItem =>
        item.id === updatedItem.id ? updatedItem : item
    );
  }

  private addImage = (): void => {
    const newItem: ILinkedImageGalleryItem = this.createItem();

    this.properties.items = [...(this.properties.items || []), newItem];
    this.properties.selectedItemId = newItem.id;
    this.loadEditorFromSelectedItem();
    this.render();
    this.openPropertyPane('image');
  };

  private selectImage = (itemId: string): void => {
    this.properties.selectedItemId = itemId;
    this.loadEditorFromSelectedItem();
    this.render();
    this.openPropertyPane('image');
  };

  private openGallerySettings = (): void => {
    this.openPropertyPane('gallery');
  };

  private openPropertyPane(view: PropertyPaneView): void {
    this.propertyPaneView = view;
    this.context.propertyPane.open();
    this.context.propertyPane.refresh();
  }

  private switchPropertyPaneView = (view: PropertyPaneView): void => {
    if (this.propertyPaneView === view) {
      return;
    }

    this.propertyPaneView = view;
    this.context.propertyPane.refresh();
  };

  private createSettingsTabs(): IPropertyPaneField<IPropertyPaneCustomFieldProps> {
    const activeView: PropertyPaneView = this.propertyPaneView;

    return {
      type: PropertyPaneFieldType.Custom,
      targetProperty: 'linkedImageGallerySettingsTabs',
      properties: {
        key: `linkedImageGallerySettingsTabs-${activeView}`,
        onRender: (element: HTMLElement): void => {
          while (element.firstChild) {
            element.removeChild(element.firstChild);
          }

          const tabList: HTMLDivElement = document.createElement('div');
          tabList.setAttribute('role', 'tablist');
          tabList.setAttribute('aria-label', 'Linked Image Gallery settings');
          tabList.style.display = 'flex';
          tabList.style.width = '100%';
          tabList.style.margin = '0 0 12px';
          tabList.style.borderBottom = '1px solid #edebe9';

          const addTab = (
            view: PropertyPaneView,
            label: string
          ): void => {
            const isActive: boolean = activeView === view;
            const button: HTMLButtonElement = document.createElement('button');

            button.type = 'button';
            button.textContent = label;
            button.setAttribute('role', 'tab');
            button.setAttribute('aria-selected', isActive ? 'true' : 'false');
            button.tabIndex = isActive ? 0 : -1;
            button.style.flex = '1 1 50%';
            button.style.minHeight = '36px';
            button.style.padding = '6px 8px';
            button.style.border = '0';
            button.style.borderBottom = isActive
              ? '3px solid #0078d4'
              : '3px solid transparent';
            button.style.background = 'transparent';
            button.style.color = isActive ? '#005a9e' : '#323130';
            button.style.fontFamily = 'inherit';
            button.style.fontSize = '14px';
            button.style.fontWeight = isActive ? '600' : '400';
            button.style.cursor = 'pointer';

            button.addEventListener('click', (): void => {
              this.switchPropertyPaneView(view);
            });

            button.addEventListener('keydown', (event: KeyboardEvent): void => {
              if (event.key !== 'ArrowLeft' && event.key !== 'ArrowRight') {
                return;
              }

              event.preventDefault();
              this.switchPropertyPaneView(
                view === 'gallery' ? 'image' : 'gallery'
              );
            });

            tabList.appendChild(button);
          };

          addTab('gallery', 'Gallery Settings');
          addTab('image', 'Image Settings');
          element.appendChild(tabList);
        },
        onDispose: (element: HTMLElement): void => {
          while (element.firstChild) {
            element.removeChild(element.firstChild);
          }
        }
      }
    };
  }

  private duplicateImage = (itemId: string): void => {
    const index: number = this.properties.items.findIndex(
      (item: ILinkedImageGalleryItem): boolean => item.id === itemId
    );

    if (index < 0) {
      return;
    }

    const duplicate: ILinkedImageGalleryItem = {
      ...this.properties.items[index],
      id: this.createId()
    };

    const items: ILinkedImageGalleryItem[] = [...this.properties.items];
    items.splice(index + 1, 0, duplicate);

    this.properties.items = items;
    this.properties.selectedItemId = duplicate.id;
    this.loadEditorFromSelectedItem();
    this.render();
    this.context.propertyPane.refresh();
  };

  private deleteImage = (itemId: string): void => {
    const item: ILinkedImageGalleryItem | undefined =
      this.properties.items.find(
        (candidate: ILinkedImageGalleryItem): boolean => candidate.id === itemId
      );

    if (!item) {
      return;
    }

    const label: string = item.captionText || item.altText || 'this image';

    if (!window.confirm(`Delete ${label}?`)) {
      return;
    }

    const deletedIndex: number = this.properties.items.findIndex(
      (candidate: ILinkedImageGalleryItem): boolean => candidate.id === itemId
    );

    this.properties.items = this.properties.items.filter(
      (candidate: ILinkedImageGalleryItem): boolean => candidate.id !== itemId
    );

    const nextIndex: number = Math.min(
      deletedIndex,
      this.properties.items.length - 1
    );

    this.properties.selectedItemId =
      nextIndex >= 0 ? this.properties.items[nextIndex].id : '';

    this.loadEditorFromSelectedItem();
    this.render();
    this.context.propertyPane.refresh();
  };

  private moveImage = (itemId: string, direction: -1 | 1): void => {
    const currentIndex: number = this.properties.items.findIndex(
      (item: ILinkedImageGalleryItem): boolean => item.id === itemId
    );
    const targetIndex: number = currentIndex + direction;

    if (
      currentIndex < 0 ||
      targetIndex < 0 ||
      targetIndex >= this.properties.items.length
    ) {
      return;
    }

    const items: ILinkedImageGalleryItem[] = [...this.properties.items];
    const movedItem: ILinkedImageGalleryItem = items[currentIndex];

    items.splice(currentIndex, 1);
    items.splice(targetIndex, 0, movedItem);

    this.properties.items = items;
    this.render();
    this.context.propertyPane.refresh();
  };

  private async uploadImageToSiteAssets(
    pickerResult: IFilePickerResult
  ): Promise<string> {
    const file: File = await pickerResult.downloadFileContent();

    if (!file) {
      throw new Error('The selected upload could not be read.');
    }

    const webUrl: string = this.context.pageContext.web.absoluteUrl;
    const currentWebServerRelativeUrl: string =
      this.context.pageContext.web.serverRelativeUrl;
    const webServerRelativeUrl: string =
      currentWebServerRelativeUrl === '/' ? '' : currentWebServerRelativeUrl;
    const targetFolderServerRelativeUrl: string = `${webServerRelativeUrl}/SiteAssets/Linked Image Gallery`;
    const escapedTargetFolder: string = this.escapeODataValue(
      targetFolderServerRelativeUrl
    );
    const createFolderUrl: string =
      `${webUrl}/_api/web/folders/` +
      `addUsingPath(decodedurl='${escapedTargetFolder}')`;

    const createFolderResponse: SPHttpClientResponse =
      await this.context.spHttpClient.post(
        createFolderUrl,
        SPHttpClient.configurations.v1,
        {
          headers: {
            Accept: 'application/json;odata.metadata=none'
          }
        }
      );

    if (!createFolderResponse.ok && createFolderResponse.status !== 409) {
      const folderError: string = await createFolderResponse.text();
      const folderAlreadyExists: boolean =
        folderError.toLowerCase().indexOf('already exists') !== -1;

      if (!folderAlreadyExists) {
        throw new Error(
          'The Linked Image Gallery folder could not be created. ' + folderError
        );
      }
    }

    const safeFileName: string = this.createSafeFileName(file.name);
    const escapedFolderUrl: string = this.escapeODataValue(
      targetFolderServerRelativeUrl
    );
    const escapedFileName: string = this.escapeODataValue(safeFileName);
    const uploadUrl: string =
      `${webUrl}/_api/web/` +
      `getfolderbyserverrelativeurl('${escapedFolderUrl}')/` +
      `files/add(overwrite=true,url='${escapedFileName}')`;

    const uploadResponse: SPHttpClientResponse =
      await this.context.spHttpClient.post(
        uploadUrl,
        SPHttpClient.configurations.v1,
        {
          body: file,
          headers: {
            Accept: 'application/json;odata.metadata=none'
          }
        }
      );

    if (!uploadResponse.ok) {
      const uploadError: string = await uploadResponse.text();
      throw new Error(`The image could not be uploaded. ${uploadError}`);
    }

    const encodedFolderPath: string = targetFolderServerRelativeUrl
      .split('/')
      .map((pathPart: string): string => encodeURIComponent(pathPart))
      .join('/');
    const encodedFileName: string = encodeURIComponent(safeFileName);

    return `${window.location.origin}${encodedFolderPath}/` + encodedFileName;
  }

  private escapeODataValue(value: string): string {
    return value.replace(/'/g, "''");
  }

  private createSafeFileName(originalFileName: string): string {
    const cleanedFileName: string = originalFileName
      .trim()
      .replace(/[~"#%&*:<>?/\\{|}]/g, '-')
      .replace(/\s+/g, ' ');
    const lastDotIndex: number = cleanedFileName.lastIndexOf('.');
    const baseName: string =
      lastDotIndex > 0
        ? cleanedFileName.substring(0, lastDotIndex)
        : cleanedFileName;
    const extension: string =
      lastDotIndex > 0 ? cleanedFileName.substring(lastDotIndex) : '';
    const timestamp: string = new Date().toISOString().replace(/[-:.TZ]/g, '');

    return `${baseName}-${timestamp}${extension}`;
  }

  private validateHexColor(value: string): string {
    return /^#(?:[0-9a-fA-F]{3}|[0-9a-fA-F]{6})$/.test((value || '').trim())
      ? ''
      : 'Enter a HEX colour such as #FFFFFF or #FFF.';
  }

  private validateNumberText(
    value: string,
    minimum: number,
    maximum: number
  ): string {
    const parsed: number = Number(value);

    if (!Number.isFinite(parsed)) {
      return 'Enter a number.';
    }

    if (parsed < minimum || parsed > maximum) {
      return `Enter a value from ${minimum} to ${maximum}.`;
    }

    return '';
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const selectedItem: ILinkedImageGalleryItem | undefined =
      this.getSelectedItem();
    const selectedIndex: number = selectedItem
      ? this.properties.items.findIndex(
          (item: ILinkedImageGalleryItem): boolean =>
            item.id === selectedItem.id
        )
      : -1;

    const settingsTabs: IPropertyPaneField<IPropertyPaneCustomFieldProps> =
      this.createSettingsTabs();

    const imageOptions = (this.properties.items || []).map(
      (
        item: ILinkedImageGalleryItem,
        index: number
      ): { key: string; text: string } => ({
        key: item.id,
        text: item.captionText || item.altText || `Image ${index + 1}`
      })
    );

    const imageDetailFields = selectedItem
      ? [
          PropertyFieldFilePicker('editorFilePickerResult', {
            // PnP FilePicker exposes a conflicting SPFx context type.
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            context: this.context as any,
            filePickerResult: this.properties
              .editorFilePickerResult as IFilePickerResult,
            onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
            properties: this.properties,
            onSave: async (result: IFilePickerResult): Promise<void> => {
              this.properties.editorFilePickerResult = result;

              try {
                this.properties.editorImageUrl =
                  result.fileAbsoluteUrl ||
                  (await this.uploadImageToSiteAssets(result));
                this.updateSelectedItemFromEditor();
                this.render();
                this.context.propertyPane.refresh();
              } catch (error: unknown) {
                const errorMessage: string =
                  error instanceof Error
                    ? error.message
                    : 'An unknown upload error occurred.';

                console.error(
                  'Linked Image Gallery upload failed:',
                  errorMessage
                );
                window.alert(
                  'The image could not be uploaded.\n\n' + errorMessage
                );
              }
            },
            onChanged: (result: IFilePickerResult): void => {
              this.properties.editorFilePickerResult = result;
            },
            key: `linkedImageGalleryFilePicker-${selectedItem.id}`,
            label: 'Choose image',
            buttonLabel: 'Browse for image',
            accepts: ['.jpg', '.jpeg', '.png', '.gif', '.webp', '.svg'],
            hideWebSearchTab: true,
            hideOneDriveTab: true,
            hideLocalUploadTab: false,
            includePageLibraries: false
          }),
          PropertyPaneTextField('editorImageUrl', {
            label: 'Or enter an image URL',
            description: 'Paste an image URL instead of using Browse.'
          }),
          PropertyPaneTextField('editorAltText', {
            label: 'Alternative text',
            description: 'Describe the image or its destination.'
          }),
          PropertyPaneTextField('editorCaptionText', {
            label: 'Caption'
          }),
          PropertyPaneTextField('editorTooltip', {
            label: 'Tooltip'
          }),
          PropertyPaneTextField('editorLinkUrl', {
            label: 'Destination URL'
          }),
          PropertyPaneToggle('editorOpenInNewTab', {
            label: 'Open in a new tab',
            onText: 'Yes',
            offText: 'No'
          })
        ]
      : [
          PropertyPaneLabel('noSelectedImage', {
            text: 'Add an image, then select it to edit its details.'
          })
        ];

    const overrideAppearanceFields =
      selectedItem && this.properties.editorOverrideAppearance
        ? [
            PropertyPaneTextField('editorImageWidth', {
              label: 'Image width (px)',
              onGetErrorMessage: (value: string): string =>
                this.validateNumberText(value, 40, 2000)
            }),
            PropertyPaneTextField('editorImageHeight', {
              label: 'Image height (px)',
              onGetErrorMessage: (value: string): string =>
                this.validateNumberText(value, 40, 1400)
            }),
            PropertyPaneDropdown('editorImageFit', {
              label: 'Image fit',
              options: [
                { key: 'cover', text: 'Cover - fill and crop' },
                { key: 'contain', text: 'Contain - show whole image' },
                { key: 'original', text: 'Original proportions' }
              ]
            }),
            PropertyPaneDropdown('editorImageShape', {
              label: 'Image shape',
              options: [
                { key: 'standard', text: 'Standard' },
                { key: 'circle', text: 'Circle' }
              ]
            }),
            PropertyPaneDropdown('editorCardAlignment', {
              label: 'Image alignment in its grid cell',
              options: [
                { key: 'left', text: 'Left' },
                { key: 'centre', text: 'Centre' },
                { key: 'right', text: 'Right' }
              ]
            }),
            PropertyPaneToggle('editorRoundedCorners', {
              label: 'Rounded corners',
              onText: 'On',
              offText: 'Off'
            }),
            PropertyPaneToggle('editorEnableHoverEffect', {
              label: 'Hover effect',
              onText: 'On',
              offText: 'Off'
            }),
            PropertyPaneTextField('editorCaptionFontSize', {
              label: 'Caption font size (px)',
              onGetErrorMessage: (value: string): string =>
                this.validateNumberText(value, 8, 96)
            }),
            PropertyPaneTextField('editorCaptionTextColor', {
              label: 'Caption text colour',
              onGetErrorMessage: this.validateHexColor.bind(this)
            }),
            PropertyPaneTextField('editorCaptionBackgroundColor', {
              label: 'Caption background colour',
              onGetErrorMessage: this.validateHexColor.bind(this)
            }),
            PropertyPaneSlider('editorCaptionBackgroundTransparency', {
              label: 'Caption background transparency',
              min: 0,
              max: 100,
              step: 1,
              showValue: true
            }),
            PropertyPaneTextField('editorCaptionCornerRadius', {
              label: 'Caption corner radius (px)',
              description: 'Use 0 for square corners.',
              onGetErrorMessage: (value: string): string =>
                this.validateNumberText(value, 0, 30)
            }),
            PropertyPaneToggle('editorCaptionRoundTopCorners', {
              label: 'Round top caption corners',
              onText: 'On',
              offText: 'Off'
            }),
            PropertyPaneToggle('editorCaptionRoundBottomCorners', {
              label: 'Round bottom caption corners',
              onText: 'On',
              offText: 'Off'
            }),
            PropertyPaneTextField('editorCaptionWidth', {
              label: 'Caption width (px)',
              description: '0 matches the image width.',
              onGetErrorMessage: (value: string): string =>
                this.validateNumberText(value, 0, 2000)
            }),
            PropertyPaneTextField('editorCaptionHeight', {
              label: 'Caption height (px)',
              description: '0 uses automatic height.',
              onGetErrorMessage: (value: string): string =>
                this.validateNumberText(value, 0, 1000)
            }),
            PropertyPaneTextField('editorCaptionPaddingTop', {
              label: 'Caption padding top (px)',
              onGetErrorMessage: (value: string): string =>
                this.validateNumberText(value, 0, 200)
            }),
            PropertyPaneTextField('editorCaptionPaddingRight', {
              label: 'Caption padding right (px)',
              onGetErrorMessage: (value: string): string =>
                this.validateNumberText(value, 0, 200)
            }),
            PropertyPaneTextField('editorCaptionPaddingBottom', {
              label: 'Caption padding bottom (px)',
              onGetErrorMessage: (value: string): string =>
                this.validateNumberText(value, 0, 200)
            }),
            PropertyPaneTextField('editorCaptionPaddingLeft', {
              label: 'Caption padding left (px)',
              onGetErrorMessage: (value: string): string =>
                this.validateNumberText(value, 0, 200)
            }),
            PropertyPaneDropdown('editorCaptionBoxAlignment', {
              label: 'Caption box alignment',
              options: [
                { key: 'left', text: 'Left' },
                { key: 'centre', text: 'Centre' },
                { key: 'right', text: 'Right' }
              ]
            }),
            PropertyPaneDropdown('editorCaptionTextAlignment', {
              label: 'Caption text alignment',
              options: [
                { key: 'left', text: 'Left' },
                { key: 'centre', text: 'Centre' },
                { key: 'right', text: 'Right' }
              ]
            }),
            PropertyPaneTextField('editorCaptionHoverTextColor', {
              label: 'Caption hover text colour',
              onGetErrorMessage: this.validateHexColor.bind(this)
            }),
            PropertyPaneTextField('editorCaptionHoverBackgroundColor', {
              label: 'Caption hover background colour',
              onGetErrorMessage: this.validateHexColor.bind(this)
            })
          ]
        : [];

    const imageSettingsPage = {
      header: {
        description:
          'Image Settings — choose an image and configure its link, ' +
          'caption, styling and individual overrides.'
      },
      groups: [
        {
          groupName: '',
          groupFields: [settingsTabs]
        },
        {
          groupName: 'Image Settings',
          groupFields: [
            PropertyPaneDropdown('selectedItemId', {
              label: 'Selected image',
              options: imageOptions,
              disabled: imageOptions.length === 0
            }),
            PropertyPaneButton('addImageButton', {
              text: 'Add Image',
              buttonType: PropertyPaneButtonType.Primary,
              onClick: this.addImage
            }),
            PropertyPaneButton('duplicateImageButton', {
              text: 'Duplicate selected image',
              buttonType: PropertyPaneButtonType.Normal,
              disabled: !selectedItem,
              onClick: (): void => {
                if (selectedItem) {
                  this.duplicateImage(selectedItem.id);
                }
              }
            }),
            PropertyPaneButton('moveImageUpButton', {
              text: 'Move selected image left/up',
              buttonType: PropertyPaneButtonType.Normal,
              disabled: selectedIndex <= 0,
              onClick: (): void => {
                if (selectedItem) {
                  this.moveImage(selectedItem.id, -1);
                }
              }
            }),
            PropertyPaneButton('moveImageDownButton', {
              text: 'Move selected image right/down',
              buttonType: PropertyPaneButtonType.Normal,
              disabled:
                selectedIndex < 0 ||
                selectedIndex >= this.properties.items.length - 1,
              onClick: (): void => {
                if (selectedItem) {
                  this.moveImage(selectedItem.id, 1);
                }
              }
            }),
            PropertyPaneButton('deleteImageButton', {
              text: 'Delete selected image',
              buttonType: PropertyPaneButtonType.Normal,
              disabled: !selectedItem,
              onClick: (): void => {
                if (selectedItem) {
                  this.deleteImage(selectedItem.id);
                }
              }
            })
          ]
        },
        {
          groupName: 'Selected image details',
          groupFields: imageDetailFields
        },
        {
          groupName: 'Selected image appearance',
          groupFields: selectedItem
            ? [
                PropertyPaneToggle('editorOverrideAppearance', {
                  label: 'Override gallery defaults',
                  onText: 'On',
                  offText: 'Off'
                }),
                ...overrideAppearanceFields
              ]
            : [
                PropertyPaneLabel('noSelectedAppearance', {
                  text: 'No image is selected.'
                })
              ]
        }
      ]
    };

    const gallerySettingsPage = {
      header: {
        description:
          'Gallery Settings — set layout, spacing, alignment and the ' +
          'appearance used by images without individual overrides.'
      },
      groups: [
        {
          groupName: '',
          groupFields: [settingsTabs]
        },
        {
          groupName: 'Gallery layout',
          groupFields: [
            PropertyPaneSlider('imagesPerRow', {
              label: 'Maximum images per row',
              min: 1,
              max: 12,
              step: 1,
              showValue: true
            }),
            PropertyPaneSlider('horizontalGap', {
              label: 'Horizontal gap (px)',
              min: 0,
              max: 100,
              step: 1,
              showValue: true
            }),
            PropertyPaneSlider('verticalGap', {
              label: 'Vertical gap (px)',
              min: 0,
              max: 100,
              step: 1,
              showValue: true
            }),
            PropertyPaneDropdown('galleryAlignment', {
              label: 'Gallery alignment',
              options: [
                { key: 'left', text: 'Left' },
                { key: 'centre', text: 'Centre' },
                { key: 'right', text: 'Right' }
              ]
            }),
            PropertyPaneToggle('responsive', {
              label: 'Responsive layout',
              onText: 'On',
              offText: 'Off'
            })
          ]
        },
        {
          groupName: 'Default image appearance',
          groupFields: [
            PropertyPaneSlider('defaultImageWidth', {
              label: 'Image width (px)',
              min: 40,
              max: 1600,
              step: 10,
              showValue: true
            }),
            PropertyPaneSlider('defaultImageHeight', {
              label: 'Image height (px)',
              min: 40,
              max: 1000,
              step: 10,
              showValue: true
            }),
            PropertyPaneDropdown('defaultImageFit', {
              label: 'Image fit',
              options: [
                { key: 'cover', text: 'Cover - fill and crop' },
                { key: 'contain', text: 'Contain - show whole image' },
                { key: 'original', text: 'Original proportions' }
              ]
            }),
            PropertyPaneDropdown('defaultImageShape', {
              label: 'Image shape',
              options: [
                { key: 'standard', text: 'Standard' },
                { key: 'circle', text: 'Circle' }
              ]
            }),
            PropertyPaneDropdown('defaultCardAlignment', {
              label: 'Image alignment in its grid cell',
              options: [
                { key: 'left', text: 'Left' },
                { key: 'centre', text: 'Centre' },
                { key: 'right', text: 'Right' }
              ]
            }),
            PropertyPaneToggle('defaultRoundedCorners', {
              label: 'Rounded corners',
              onText: 'On',
              offText: 'Off'
            }),
            PropertyPaneToggle('defaultEnableHoverEffect', {
              label: 'Hover effect',
              onText: 'On',
              offText: 'Off'
            })
          ]
        },
        {
          groupName: 'Default caption appearance',
          groupFields: [
            PropertyPaneTextField('defaultCaptionFontSize', {
              label: 'Caption font size (px)',
              onGetErrorMessage: (value: string): string =>
                this.validateNumberText(value, 8, 96)
            }),
            PropertyPaneTextField('defaultCaptionTextColor', {
              label: 'Caption text colour',
              onGetErrorMessage: this.validateHexColor.bind(this)
            }),
            PropertyPaneTextField('defaultCaptionBackgroundColor', {
              label: 'Caption background colour',
              onGetErrorMessage: this.validateHexColor.bind(this)
            }),
            PropertyPaneSlider('defaultCaptionBackgroundTransparency', {
              label: 'Background transparency',
              min: 0,
              max: 100,
              step: 1,
              showValue: true
            }),
            PropertyPaneTextField('defaultCaptionCornerRadius', {
              label: 'Caption corner radius (px)',
              description: 'Use 0 for square corners.',
              onGetErrorMessage: (value: string): string =>
                this.validateNumberText(value, 0, 30)
            }),
            PropertyPaneToggle('defaultCaptionRoundTopCorners', {
              label: 'Round top caption corners',
              onText: 'On',
              offText: 'Off'
            }),
            PropertyPaneToggle('defaultCaptionRoundBottomCorners', {
              label: 'Round bottom caption corners',
              onText: 'On',
              offText: 'Off'
            }),
            PropertyPaneSlider('defaultCaptionWidth', {
              label: 'Caption width (px; 0 = image width)',
              min: 0,
              max: 1600,
              step: 10,
              showValue: true
            }),
            PropertyPaneSlider('defaultCaptionHeight', {
              label: 'Caption height (px; 0 = automatic)',
              min: 0,
              max: 600,
              step: 5,
              showValue: true
            }),
            PropertyPaneSlider('defaultCaptionPaddingTop', {
              label: 'Padding top (px)',
              min: 0,
              max: 100,
              step: 1,
              showValue: true
            }),
            PropertyPaneSlider('defaultCaptionPaddingRight', {
              label: 'Padding right (px)',
              min: 0,
              max: 100,
              step: 1,
              showValue: true
            }),
            PropertyPaneSlider('defaultCaptionPaddingBottom', {
              label: 'Padding bottom (px)',
              min: 0,
              max: 100,
              step: 1,
              showValue: true
            }),
            PropertyPaneSlider('defaultCaptionPaddingLeft', {
              label: 'Padding left (px)',
              min: 0,
              max: 100,
              step: 1,
              showValue: true
            }),
            PropertyPaneDropdown('defaultCaptionBoxAlignment', {
              label: 'Caption box alignment',
              options: [
                { key: 'left', text: 'Left' },
                { key: 'centre', text: 'Centre' },
                { key: 'right', text: 'Right' }
              ]
            }),
            PropertyPaneDropdown('defaultCaptionTextAlignment', {
              label: 'Caption text alignment',
              options: [
                { key: 'left', text: 'Left' },
                { key: 'centre', text: 'Centre' },
                { key: 'right', text: 'Right' }
              ]
            }),
            PropertyPaneTextField('defaultCaptionHoverTextColor', {
              label: 'Caption hover text colour',
              onGetErrorMessage: this.validateHexColor.bind(this)
            }),
            PropertyPaneTextField('defaultCaptionHoverBackgroundColor', {
              label: 'Caption hover background colour',
              onGetErrorMessage: this.validateHexColor.bind(this)
            })
          ]
        }
      ]
    };

    return {
      pages: [
        this.propertyPaneView === 'image'
          ? imageSettingsPage
          : gallerySettingsPage
      ]
    };
  }
}
