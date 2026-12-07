export type PageGridFormat = '3x4' | '3x3';

export type LayoutMode = 'auto' | '3x4' | '3x3';

export type CameraAspectRatio = 'original' | '3:4' | '1:1' | '9:16' | '4:3' | '16:9';

export interface PhotoItem {
  id: string;
  name: string;
  dataUrl: string;
  width: number;
  height: number;
  aspectRatio: number;
  originalBytes: number;
  compressedBytes: number;
  comment: string;
  source: 'camera' | 'gallery' | 'sample';
  createdAt: number;
}

export interface LayoutPage {
  pageNumber: number;
  format: PageGridFormat;
  columns: 3;
  rows: 3 | 4;
  capacity: 9 | 12;
  items: PhotoItem[];
  reason: 'fits-3x4' | 'comments-require-3x3' | 'manual-3x4' | 'manual-3x3';
}
