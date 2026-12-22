/**
 * Accessible drag-and-drop file uploader with optional one-click template download.
 */

import { useRef, useState, type DragEvent } from 'react';
import { cx, slotProps, type SheetGuardStylingProps } from './types.js';

export interface SheetDropzoneProps extends SheetGuardStylingProps {
  onFileSelect: (file: File) => void;
  onDownloadTemplate?: () => void;
  accept?: string;
  disabled?: boolean;
  title?: string;
  hint?: string;
}

export function SheetDropzone({
  onFileSelect,
  onDownloadTemplate,
  accept = '.xlsx,.xls,.csv',
  disabled = false,
  title = 'Drop your Excel or CSV file here',
  hint = 'Supports .xlsx, .xls, and .csv up to hundreds of thousands of rows',
  unstyled,
  classNames,
  styles,
}: SheetDropzoneProps) {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const [dragging, setDragging] = useState(false);

  const styling: SheetGuardStylingProps = { unstyled, classNames, styles };

  const handleFiles = (files: FileList | null) => {
    const file = files?.[0];
    if (file && !disabled) {
      onFileSelect(file);
    }
  };

  const handleDragOver = (event: DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    if (!disabled) setDragging(true);
  };

  const handleDragLeave = (event: DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    setDragging(false);
  };

  const handleDrop = (event: DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    setDragging(false);
    handleFiles(event.dataTransfer.files);
  };

  const dropzoneSlot = slotProps(
    'dropzone',
    'sg-dropzone',
    styling,
    cx(dragging && !unstyled && 'sg-dropzone-active', dragging && classNames?.dropzoneActive),
  );

  return (
    <div
      {...dropzoneSlot}
      data-dragging={dragging ? 'true' : 'false'}
      role="button"
      tabIndex={disabled ? -1 : 0}
      aria-disabled={disabled}
      onClick={() => !disabled && inputRef.current?.click()}
      onKeyDown={(e) => {
        if (!disabled && (e.key === 'Enter' || e.key === ' ')) {
          e.preventDefault();
          inputRef.current?.click();
        }
      }}
      onDragOver={handleDragOver}
      onDragLeave={handleDragLeave}
      onDrop={handleDrop}
    >
      <input
        ref={inputRef}
        type="file"
        accept={accept}
        disabled={disabled}
        style={{ display: 'none' }}
        onChange={(e) => {
          handleFiles(e.target.files);
          // Reset input so selecting the same file again still triggers onChange.
          e.target.value = '';
        }}
      />

      <p className={!unstyled ? 'sg-dropzone-title' : undefined}>{title}</p>
      <p className={!unstyled ? 'sg-dropzone-hint' : undefined}>{hint}</p>

      <div
        className={!unstyled ? 'sg-actions' : undefined}
        style={!unstyled ? { justifyContent: 'center' } : undefined}
        onClick={(e) => e.stopPropagation()}
      >
        <button
          type="button"
          disabled={disabled}
          {...slotProps('primaryButton', 'sg-btn sg-btn-primary', styling)}
          onClick={() => inputRef.current?.click()}
        >
          Choose File
        </button>

        {onDownloadTemplate && (
          <button
            type="button"
            disabled={disabled}
            {...slotProps('secondaryButton', 'sg-btn sg-btn-secondary', styling)}
            onClick={onDownloadTemplate}
          >
            Download Template (.xlsx)
          </button>
        )}
      </div>
    </div>
  );
}
