export type LinkedImageGalleryAlignment =
  | 'left'
  | 'centre'
  | 'right';

export type LinkedImageGalleryImageFit =
  | 'cover'
  | 'contain'
  | 'original';

export type LinkedImageGalleryImageShape =
  | 'standard'
  | 'circle';

export interface ILinkedImageGalleryAppearance {
  imageWidth: number;
  imageHeight: number;
  imageFit: LinkedImageGalleryImageFit;
  imageShape: LinkedImageGalleryImageShape;
  cardAlignment: LinkedImageGalleryAlignment;
  roundedCorners: boolean;
  enableHoverEffect: boolean;

  captionFontSize: number;
  captionTextColor: string;
  captionBackgroundColor: string;
  captionBackgroundTransparency: number;
  captionCornerRadius: number;
  captionRoundTopCorners: boolean;
  captionRoundBottomCorners: boolean;
  captionWidth: number;
  captionHeight: number;
  captionPaddingTop: number;
  captionPaddingRight: number;
  captionPaddingBottom: number;
  captionPaddingLeft: number;
  captionBoxAlignment: LinkedImageGalleryAlignment;
  captionTextAlignment: LinkedImageGalleryAlignment;
  captionHoverTextColor: string;
  captionHoverBackgroundColor: string;
}

export interface ILinkedImageGalleryItem
  extends ILinkedImageGalleryAppearance {
  id: string;
  imageUrl: string;
  linkUrl: string;
  altText: string;
  tooltip: string;
  openInNewTab: boolean;
  captionText: string;
  overrideAppearance: boolean;
}
