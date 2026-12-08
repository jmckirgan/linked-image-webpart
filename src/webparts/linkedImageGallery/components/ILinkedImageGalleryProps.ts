import {
  ILinkedImageGalleryAppearance,
  ILinkedImageGalleryItem,
  LinkedImageGalleryAlignment
} from './ILinkedImageGalleryItem';

export interface ILinkedImageGalleryProps {
  items: ILinkedImageGalleryItem[];
  defaults: ILinkedImageGalleryAppearance;

  horizontalGap: number;
  verticalGap: number;
  imagesPerRow: number;
  responsive: boolean;
  galleryAlignment: LinkedImageGalleryAlignment;
  isEditMode: boolean;

  onAddImage: () => void;
  onOpenGallerySettings: () => void;
  onEditImage: (itemId: string) => void;
  onDuplicateImage: (itemId: string) => void;
  onDeleteImage: (itemId: string) => void;
  onMoveImage: (itemId: string, direction: -1 | 1) => void;
}
