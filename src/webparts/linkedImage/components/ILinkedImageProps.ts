export type LinkedImageAlignment =
  | 'left'
  | 'centre'
  | 'right';

export type CaptionAlignment =
  | 'left'
  | 'centre'
  | 'right';

export type CaptionBoxAlignment =
  | 'left'
  | 'centre'
  | 'right';

export type ImageFit =
  | 'cover'
  | 'contain'
  | 'original';

export type ImageShape =
  | 'standard'
  | 'circle';

export interface ILinkedImageProps {
  imageUrl: string;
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

  /*
   * These properties are optional so that any other existing code which
   * renders LinkedImage directly continues to compile and receives the
   * same visual defaults as earlier versions.
   */
  captionBackgroundColor?: string;
  captionBackgroundTransparency?: number;
  captionTextColor?: string;
  captionWidth?: number;
  captionHeight?: number;
  captionPaddingTop?: number;
  captionPaddingRight?: number;
  captionPaddingBottom?: number;
  captionPaddingLeft?: number;
  captionBoxAlignment?: CaptionBoxAlignment;
}
