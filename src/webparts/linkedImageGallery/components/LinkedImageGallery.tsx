import * as React from 'react';

import styles from './LinkedImageGallery.module.scss';

import {
  ILinkedImageGalleryAppearance,
  ILinkedImageGalleryItem,
  LinkedImageGalleryAlignment
} from './ILinkedImageGalleryItem';

import { ILinkedImageGalleryProps } from './ILinkedImageGalleryProps';

type CaptionStyle = React.CSSProperties & {
  '--caption-color': string;
  '--caption-background': string;
  '--caption-hover-color': string;
  '--caption-hover-background': string;
};

const clamp = (value: number, minimum: number, maximum: number): number =>
  Math.min(maximum, Math.max(minimum, value));

const getAlignmentValue = (
  alignment: LinkedImageGalleryAlignment
): React.CSSProperties['justifyContent'] => {
  if (alignment === 'left') {
    return 'flex-start';
  }

  if (alignment === 'right') {
    return 'flex-end';
  }

  return 'center';
};

const getMarginStyle = (
  alignment: LinkedImageGalleryAlignment
): Pick<React.CSSProperties, 'marginLeft' | 'marginRight'> => {
  if (alignment === 'left') {
    return {
      marginLeft: 0,
      marginRight: 'auto'
    };
  }

  if (alignment === 'right') {
    return {
      marginLeft: 'auto',
      marginRight: 0
    };
  }

  return {
    marginLeft: 'auto',
    marginRight: 'auto'
  };
};

const hexToRgba = (value: string, transparency: number): string => {
  const normalised: string = (value || '#FFFFFF').trim().replace(/^#/, '');

  const expanded: string =
    normalised.length === 3
      ? normalised
          .split('')
          .map((character: string): string => `${character}${character}`)
          .join('')
      : normalised;

  if (!/^[0-9a-fA-F]{6}$/.test(expanded)) {
    return `rgba(255, 255, 255, ${1 - clamp(transparency, 0, 100) / 100})`;
  }

  const red: number = parseInt(expanded.substring(0, 2), 16);
  const green: number = parseInt(expanded.substring(2, 4), 16);
  const blue: number = parseInt(expanded.substring(4, 6), 16);
  const alpha: number = 1 - clamp(transparency, 0, 100) / 100;

  return `rgba(${red}, ${green}, ${blue}, ${alpha})`;
};

const resolveAppearance = (
  item: ILinkedImageGalleryItem,
  defaults: ILinkedImageGalleryAppearance
): ILinkedImageGalleryAppearance => {
  if (!item.overrideAppearance) {
    return defaults;
  }

  return {
    ...defaults,
    ...item,
    captionHoverTextColor:
      item.captionHoverTextColor || defaults.captionHoverTextColor,
    captionHoverBackgroundColor:
      item.captionHoverBackgroundColor || defaults.captionHoverBackgroundColor
  };
};

type ToolbarIconName =
  | 'add'
  | 'settings'
  | 'edit'
  | 'previous'
  | 'next'
  | 'copy'
  | 'delete';

interface IToolbarIconProps {
  name: ToolbarIconName;
}

const ToolbarIcon: React.FC<IToolbarIconProps> = ({ name }) => {
  const commonProps: React.SVGProps<SVGSVGElement> = {
    className: styles.toolbarIcon,
    viewBox: '0 0 20 20',
    'aria-hidden': true
  };

  switch (name) {
    case 'add':
      return (
        <svg {...commonProps}>
          <path d="M9 3h2v6h6v2h-6v6H9v-6H3V9h6V3z" />
        </svg>
      );

    case 'settings':
      return (
        <svg {...commonProps}>
          <path d="M17.4 11.2a7.9 7.9 0 0 0 0-2.4l2-1.5-2-3.4-2.4 1a7.4 7.4 0 0 0-2-1.2L12.7 1H8.8l-.3 2.7a7.4 7.4 0 0 0-2 1.2l-2.4-1-2 3.4 2 1.5a7.9 7.9 0 0 0 0 2.4l-2 1.5 2 3.4 2.4-1a7.4 7.4 0 0 0 2 1.2l.3 2.7h3.9l.3-2.7a7.4 7.4 0 0 0 2-1.2l2.4 1 2-3.4-2-1.5zM10.8 14a4 4 0 1 1 0-8 4 4 0 0 1 0 8zm0-2a2 2 0 1 0 0-4 2 2 0 0 0 0 4z" />
        </svg>
      );

    case 'edit':
      return (
        <svg {...commonProps}>
          <path d="M14.69 2.29a1 1 0 0 1 1.42 0l1.6 1.6a1 1 0 0 1 0 1.42L7.02 16H3v-4.02L13.69 2.29h1zm.71 1.42L5 13.1V14h.9l9.39-10.4.11.11z" />
        </svg>
      );

    case 'previous':
      return (
        <svg {...commonProps}>
          <path d="m12.7 4.3-1.4-1.4L4.2 10l7.1 7.1 1.4-1.4L7 10l5.7-5.7z" />
        </svg>
      );

    case 'next':
      return (
        <svg {...commonProps}>
          <path d="m7.3 4.3 1.4-1.4 7.1 7.1-7.1 7.1-1.4-1.4L13 10 7.3 4.3z" />
        </svg>
      );

    case 'copy':
      return (
        <svg {...commonProps}>
          <path d="M6 2h9a2 2 0 0 1 2 2v9h-2V4H6V2zm-3 4h9a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H3a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2zm0 2v8h9V8H3z" />
        </svg>
      );

    case 'delete':
      return (
        <svg {...commonProps}>
          <path d="M7 2h6l1 2h4v2H2V4h4l1-2zm-2 6h10l-1 10H6L5 8zm3 2v6h2v-6H8zm4 0v6h2v-6h-2z" />
        </svg>
      );

    default:
      return null;
  }
};

const LinkedImageGallery: React.FC<ILinkedImageGalleryProps> = ({
  items,
  defaults,
  horizontalGap,
  verticalGap,
  imagesPerRow,
  responsive,
  galleryAlignment,
  isEditMode,
  onAddImage,
  onOpenGallerySettings,
  onEditImage,
  onDuplicateImage,
  onDeleteImage,
  onMoveImage
}) => {
  const galleryRef = React.useRef<HTMLDivElement>(null);
  const [containerWidth, setContainerWidth] = React.useState<number>(0);
  const [selectedItemId, setSelectedItemId] = React.useState<string>('');

  React.useEffect((): (() => void) => {
    const element: HTMLDivElement | null = galleryRef.current;

    if (!element) {
      return (): void => undefined;
    }

    const updateWidth = (): void => {
      setContainerWidth(element.getBoundingClientRect().width);
    };

    updateWidth();

    if (typeof ResizeObserver !== 'undefined') {
      const observer: ResizeObserver = new ResizeObserver(updateWidth);
      observer.observe(element);

      return (): void => observer.disconnect();
    }

    window.addEventListener('resize', updateWidth);
    return (): void => window.removeEventListener('resize', updateWidth);
  }, []);

  const safeHorizontalGap: number = clamp(horizontalGap, 0, 200);
  const safeVerticalGap: number = clamp(verticalGap, 0, 200);
  const maximumColumns: number = clamp(Math.round(imagesPerRow), 1, 12);

  const widestCard: number = items.reduce(
    (currentMaximum: number, item: ILinkedImageGalleryItem): number => {
      const appearance: ILinkedImageGalleryAppearance = resolveAppearance(
        item,
        defaults
      );
      const captionWidth: number =
        appearance.captionWidth > 0
          ? appearance.captionWidth
          : appearance.imageWidth;

      return Math.max(currentMaximum, appearance.imageWidth, captionWidth);
    },
    Math.max(defaults.imageWidth, 160)
  );

  const responsiveColumns: number =
    containerWidth > 0
      ? Math.floor(
          (containerWidth + safeHorizontalGap) /
            (widestCard + safeHorizontalGap)
        )
      : maximumColumns;

  const effectiveColumns: number = responsive
    ? clamp(responsiveColumns, 1, maximumColumns)
    : maximumColumns;

  const renderCard = (
    item: ILinkedImageGalleryItem,
    index: number
  ): React.ReactElement => {
    const appearance: ILinkedImageGalleryAppearance = resolveAppearance(
      item,
      defaults
    );

    const imageWidth: number = clamp(appearance.imageWidth, 40, 2000);
    const imageHeight: number = clamp(appearance.imageHeight, 40, 1400);
    const captionWidth: number =
      appearance.captionWidth > 0
        ? clamp(appearance.captionWidth, 40, 2000)
        : imageWidth;
    const cardWidth: number = Math.max(imageWidth, captionWidth);
    const hasImage: boolean = (item.imageUrl || '').trim().length > 0;
    const hasCaption: boolean = (item.captionText || '').trim().length > 0;
    const hasLink: boolean = (item.linkUrl || '').trim().length > 0;

    const imageStyle: React.CSSProperties =
      appearance.imageShape === 'circle'
        ? {
            width: `${imageWidth}px`,
            height: `${imageWidth}px`,
            objectFit: 'cover'
          }
        : appearance.imageFit === 'original'
          ? {
              width: `${imageWidth}px`,
              height: 'auto'
            }
          : {
              width: `${imageWidth}px`,
              height: `${imageHeight}px`,
              objectFit: appearance.imageFit
            };

    const imageFrameClassName: string = [
      styles.imageFrame,
      appearance.imageShape === 'circle' ? styles.circleImage : '',
      appearance.roundedCorners && appearance.imageShape !== 'circle'
        ? styles.roundedImage
        : ''
    ]
      .filter(Boolean)
      .join(' ');

    const cardClassName: string = [
      styles.card,
      appearance.enableHoverEffect ? styles.hoverEffect : ''
    ]
      .filter(Boolean)
      .join(' ');

    const captionCornerRadius: number = clamp(
      appearance.captionCornerRadius,
      0,
      30
    );
    const captionTopCornerRadius: number =
      appearance.captionRoundTopCorners ? captionCornerRadius : 0;
    const captionBottomCornerRadius: number =
      appearance.captionRoundBottomCorners ? captionCornerRadius : 0;

    const captionStyle: CaptionStyle = {
      width: `${captionWidth}px`,
      height:
        appearance.captionHeight > 0
          ? `${clamp(appearance.captionHeight, 20, 1000)}px`
          : 'auto',
      minHeight: appearance.captionHeight > 0 ? undefined : '1px',
      paddingTop: `${clamp(appearance.captionPaddingTop, 0, 200)}px`,
      paddingRight: `${clamp(appearance.captionPaddingRight, 0, 200)}px`,
      paddingBottom: `${clamp(appearance.captionPaddingBottom, 0, 200)}px`,
      paddingLeft: `${clamp(appearance.captionPaddingLeft, 0, 200)}px`,
      fontSize: `${clamp(appearance.captionFontSize, 8, 96)}px`,
      textAlign:
        appearance.captionTextAlignment === 'centre'
          ? 'center'
          : appearance.captionTextAlignment,
      justifyContent: getAlignmentValue(appearance.captionTextAlignment),
      ...getMarginStyle(appearance.captionBoxAlignment),
      borderRadius:
        `${captionTopCornerRadius}px ${captionTopCornerRadius}px ` +
        `${captionBottomCornerRadius}px ${captionBottomCornerRadius}px`,
      overflow: 'hidden',
      '--caption-color': appearance.captionTextColor,
      '--caption-background': hexToRgba(
        appearance.captionBackgroundColor,
        appearance.captionBackgroundTransparency
      ),
      '--caption-hover-color': appearance.captionHoverTextColor,
      '--caption-hover-background': appearance.captionHoverBackgroundColor
    };

    const cardStyle: React.CSSProperties = {
      width: `${cardWidth}px`,
      maxWidth: '100%'
    };

    const cardContent: React.ReactElement = (
      <div className={cardClassName} style={cardStyle}>
        {hasImage ? (
          <div
            className={imageFrameClassName}
            style={{
              width: `${imageWidth}px`,
              maxWidth: '100%',
              ...getMarginStyle('centre')
            }}
          >
            <img
              className={styles.image}
              src={item.imageUrl}
              alt={item.altText || ''}
              title={item.tooltip || undefined}
              style={imageStyle}
            />
          </div>
        ) : (
          <div className={styles.placeholder}>
            <div className={styles.placeholderTitle}>Image {index + 1}</div>
            <div className={styles.placeholderText}>
              Select Edit, then choose or upload an image.
            </div>
          </div>
        )}

        {hasCaption && (
          <div className={styles.caption} style={captionStyle}>
            {item.captionText}
          </div>
        )}
      </div>
    );

    const accessibleName: string =
      item.altText ||
      item.captionText ||
      item.tooltip ||
      `Linked image ${index + 1}`;

    const linkedOrEditableCard: React.ReactElement =
      hasLink && !isEditMode ? (
        <a
          className={styles.imageLink}
          href={item.linkUrl}
          target={item.openInNewTab ? '_blank' : '_self'}
          rel={item.openInNewTab ? 'noopener noreferrer' : undefined}
          aria-label={accessibleName}
        >
          {cardContent}
        </a>
      ) : isEditMode ? (
        <button
          type="button"
          className={styles.cardButton}
          aria-label={`Edit ${accessibleName}`}
          onClick={(): void => {
            setSelectedItemId(item.id);
            onEditImage(item.id);
          }}
        >
          {cardContent}
        </button>
      ) : (
        cardContent
      );

    const itemClassName: string = [
      styles.item,
      isEditMode && selectedItemId === item.id ? styles.itemSelected : ''
    ]
      .filter(Boolean)
      .join(' ');

    return (
      <div
        key={item.id}
        className={itemClassName}
        style={{
          width: `${cardWidth}px`,
          maxWidth: '100%',
          justifySelf:
            appearance.cardAlignment === 'centre'
              ? 'center'
              : appearance.cardAlignment === 'left'
                ? 'start'
                : 'end'
        }}
      >
        {linkedOrEditableCard}

        {isEditMode && (
          <div
            className={styles.toolbar}
            role="toolbar"
            aria-label={`Manage ${accessibleName}`}
          >
            <button
              type="button"
              className={styles.toolbarButton}
              title="Edit image"
              aria-label="Edit image"
              onClick={(): void => {
                setSelectedItemId(item.id);
                onEditImage(item.id);
              }}
            >
              <ToolbarIcon name="edit" />
            </button>
            <button
              type="button"
              className={styles.toolbarButton}
              title="Move left or up"
              aria-label="Move left or up"
              disabled={index === 0}
              onClick={(): void => onMoveImage(item.id, -1)}
            >
              <ToolbarIcon name="previous" />
            </button>
            <button
              type="button"
              className={styles.toolbarButton}
              title="Move right or down"
              aria-label="Move right or down"
              disabled={index === items.length - 1}
              onClick={(): void => onMoveImage(item.id, 1)}
            >
              <ToolbarIcon name="next" />
            </button>
            <button
              type="button"
              className={styles.toolbarButton}
              title="Duplicate image"
              aria-label="Duplicate image"
              onClick={(): void => onDuplicateImage(item.id)}
            >
              <ToolbarIcon name="copy" />
            </button>
            <button
              type="button"
              className={`${styles.toolbarButton} ${styles.deleteButton}`}
              title="Delete image"
              aria-label="Delete image"
              onClick={(): void => onDeleteImage(item.id)}
            >
              <ToolbarIcon name="delete" />
            </button>
          </div>
        )}
      </div>
    );
  };

  if (items.length === 0) {
    return (
      <div className={styles.galleryHost} ref={galleryRef}>
        <div className={styles.emptyState}>
          <div>
            <div className={styles.placeholderTitle}>Linked Image Gallery</div>
            <div className={styles.placeholderText}>
              Add independently linked images, captions and appearance settings.
            </div>
          </div>
          {isEditMode && (
            <div className={styles.editorActions}>
              <button
                type="button"
                className={styles.addButton}
                onClick={onAddImage}
              >
                <ToolbarIcon name="add" />
                <span>Add Image</span>
              </button>
              <button
                type="button"
                className={styles.settingsButton}
                onClick={onOpenGallerySettings}
              >
                <ToolbarIcon name="settings" />
                <span>Gallery Settings</span>
              </button>
            </div>
          )}
        </div>
      </div>
    );
  }

  return (
    <div className={styles.galleryHost} ref={galleryRef}>
      {isEditMode && (
        <div className={styles.editorActions}>
          <button
            type="button"
            className={styles.addButton}
            onClick={onAddImage}
          >
            <ToolbarIcon name="add" />
            <span>Add Image</span>
          </button>
          <button
            type="button"
            className={styles.settingsButton}
            onClick={onOpenGallerySettings}
          >
            <ToolbarIcon name="settings" />
            <span>Gallery Settings</span>
          </button>
        </div>
      )}

      <div
        className={styles.gallery}
        style={{
          gridTemplateColumns: `repeat(${effectiveColumns}, minmax(0, max-content))`,
          columnGap: `${safeHorizontalGap}px`,
          rowGap: `${safeVerticalGap}px`,
          justifyContent: getAlignmentValue(galleryAlignment),
          overflowX: responsive ? 'visible' : 'auto'
        }}
      >
        {items.map(renderCard)}
      </div>
    </div>
  );
};

export default LinkedImageGallery;
