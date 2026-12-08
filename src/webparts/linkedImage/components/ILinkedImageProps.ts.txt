export type LinkedImageAlignment =
  | 'left'
  | 'centre'
  | 'right';

export type CaptionAlignment =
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
}