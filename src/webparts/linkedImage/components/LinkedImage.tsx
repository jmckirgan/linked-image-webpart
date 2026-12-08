import * as React from 'react';
import styles from './LinkedImage.module.scss';

import {
  CaptionBoxAlignment,
  ILinkedImageProps
} from './ILinkedImageProps';

const clamp = (
  value: number,
  minimum: number,
  maximum: number
): number => Math.min(maximum, Math.max(minimum, value));

const normaliseHexColour = (
  colour: string,
  fallback: string
): string => {
  const value: string = (colour || '').trim();

  if (/^#[0-9a-f]{6}$/i.test(value)) {
    return value;
  }

  if (/^#[0-9a-f]{3}$/i.test(value)) {
    return (
      '#' +
      value.charAt(1) + value.charAt(1) +
      value.charAt(2) + value.charAt(2) +
      value.charAt(3) + value.charAt(3)
    );
  }

  return fallback;
};

const hexToRgba = (
  colour: string,
  transparency: number
): string => {
  const normalisedColour: string =
    normaliseHexColour(colour, '#ffffff');

  const red: number =
    parseInt(normalisedColour.substring(1, 3), 16);
  const green: number =
    parseInt(normalisedColour.substring(3, 5), 16);
  const blue: number =
    parseInt(normalisedColour.substring(5, 7), 16);
  const alpha: number =
    1 - clamp(transparency, 0, 100) / 100;

  return `rgba(${red}, ${green}, ${blue}, ${alpha})`;
};

const getHorizontalAlignmentClass = (
  alignment: CaptionBoxAlignment
): string => {
  if (alignment === 'left') {
    return styles.boxLeft;
  }

  if (alignment === 'right') {
    return styles.boxRight;
  }

  return styles.boxCentre;
};

const LinkedImage: React.FC<ILinkedImageProps> = ({
  imageUrl,
  linkUrl,
  altText,
  tooltip,
  openInNewTab,
  imageWidth,
  imageHeight,
  imageFit,
  imageShape,
  alignment,
  roundedCorners,
  enableHoverEffect,
  captionText,
  captionFontSize,
  captionAlignment,
  captionBackgroundColor = '#ffffff',
  captionBackgroundTransparency = 0,
  captionTextColor = '#323130',
  captionWidth = 0,
  captionHeight = 0,
  captionPaddingTop = 14,
  captionPaddingRight = 16,
  captionPaddingBottom = 14,
  captionPaddingLeft = 16,
  captionBoxAlignment = 'centre'
}) => {
  const hasImage: boolean =
    imageUrl.trim().length > 0;

  const hasLink: boolean =
    linkUrl.trim().length > 0;

  const hasCaption: boolean =
    captionText.trim().length > 0;

  const safeImageWidth: number =
    Math.max(40, imageWidth || 300);

  const safeImageHeight: number =
    Math.max(40, imageHeight || 200);

  const effectiveCaptionWidth: number =
    captionWidth > 0
      ? captionWidth
      : safeImageWidth;

  const cardWidth: number =
    Math.max(
      safeImageWidth,
      hasCaption ? effectiveCaptionWidth : 0
    );

  const containerAlignmentClass: string =
    alignment === 'left'
      ? styles.left
      : alignment === 'right'
        ? styles.right
        : styles.centre;

  const containerClassName: string = [
    styles.linkedImage,
    containerAlignmentClass
  ]
    .filter(Boolean)
    .join(' ');

  const boxAlignmentClass: string =
    getHorizontalAlignmentClass(captionBoxAlignment);

  const cardClassName: string = [
    styles.card,
    imageShape === 'circle'
      ? styles.circleCard
      : '',
    roundedCorners && imageShape !== 'circle'
      ? styles.roundedCard
      : '',
    enableHoverEffect
      ? styles.hoverEffect
      : ''
  ]
    .filter(Boolean)
    .join(' ');

  const captionAlignmentClass: string =
    captionAlignment === 'left'
      ? styles.captionLeft
      : captionAlignment === 'right'
        ? styles.captionRight
        : styles.captionCentre;

  const captionClassName: string = [
    styles.caption,
    captionAlignmentClass,
    boxAlignmentClass
  ]
    .filter(Boolean)
    .join(' ');

  const imageFrameClassName: string = [
    styles.imageFrame,
    boxAlignmentClass
  ]
    .filter(Boolean)
    .join(' ');

  const imageStyle: React.CSSProperties =
    imageShape === 'circle'
      ? {
          width: `${safeImageWidth}px`,
          height: `${safeImageWidth}px`,
          maxWidth: '100%',
          objectFit: 'cover',
          borderRadius: '50%'
        }
      : imageFit === 'original'
        ? {
            width: '100%',
            height: 'auto'
          }
        : {
            width: '100%',
            height: `${safeImageHeight}px`,
            objectFit: imageFit
          };

  const captionStyle: React.CSSProperties = {
    width: `${effectiveCaptionWidth}px`,
    maxWidth: '100%',
    height:
      captionHeight > 0
        ? `${captionHeight}px`
        : undefined,
    paddingTop: `${Math.max(0, captionPaddingTop)}px`,
    paddingRight: `${Math.max(0, captionPaddingRight)}px`,
    paddingBottom: `${Math.max(0, captionPaddingBottom)}px`,
    paddingLeft: `${Math.max(0, captionPaddingLeft)}px`,
    fontSize: `${Math.max(8, captionFontSize || 18)}px`
  };

  const imageFrameStyle: React.CSSProperties = {
    width: `${safeImageWidth}px`,
    maxWidth: '100%'
  };

  const cardStyle = {
    width: `${cardWidth}px`,
    maxWidth: '100%',
    '--linked-image-caption-background':
      hexToRgba(
        captionBackgroundColor,
        captionBackgroundTransparency
      ),
    '--linked-image-caption-text':
      normaliseHexColour(
        captionTextColor,
        '#323130'
      )
  } as React.CSSProperties & {
    [key: string]: string | number | undefined;
  };

  if (!hasImage) {
    return (
      <div className={containerClassName}>
        <div
          className={styles.placeholder}
          style={{
            width: `${safeImageWidth}px`,
            maxWidth: '100%'
          }}
        >
          <div
            className={styles.placeholderIcon}
            aria-hidden="true"
          >
            Image
          </div>
          <div className={styles.placeholderTitle}>
            Linked Image
          </div>
          <div className={styles.placeholderText}>
            Open the web-part properties and choose an image.
          </div>
        </div>
      </div>
    );
  }

  const cardContent: React.ReactElement = (
    <div
      className={cardClassName}
      style={cardStyle}
    >
      <div
        className={imageFrameClassName}
        style={imageFrameStyle}
      >
        <img
          className={styles.image}
          src={imageUrl}
          alt={altText || ''}
          title={tooltip || undefined}
          style={imageStyle}
        />
      </div>

      {hasCaption && (
        <div
          className={captionClassName}
          style={captionStyle}
        >
          <span className={styles.captionText}>
            {captionText}
          </span>
        </div>
      )}
    </div>
  );

  return (
    <div className={containerClassName}>
      {hasLink ? (
        <a
          className={styles.imageLink}
          href={linkUrl}
          target={
            openInNewTab
              ? '_blank'
              : '_self'
          }
          rel={
            openInNewTab
              ? 'noopener noreferrer'
              : undefined
          }
          aria-label={
            altText ||
            captionText ||
            tooltip ||
            'Open link'
          }
        >
          {cardContent}
        </a>
      ) : (
        cardContent
      )}
    </div>
  );
};

export default LinkedImage;
