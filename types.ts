
export interface EbookChapter {
  title: string;
  content: string;
}

export interface EbookData {
  title: string;
  author: string;
  genre: string;
  synopsis: string;
  chapters: EbookChapter[];
  coverUrl?: string;
}

export interface ProcessingStatus {
  step: 'idle' | 'uploading' | 'analyzing' | 'generating_content' | 'generating_cover' | 'ready' | 'error';
  message: string;
}

export type ThemeType = 'classic' | 'modern' | 'minimalist' | 'manuscript';

export type TextModelType = 'gemini-3-flash-preview' | 'gemini-3-pro-preview' | 'gemini-flash-lite-latest';
export type ImageModelType = 'gemini-2.5-flash-image' | 'gemini-3-pro-image-preview';

export interface AIModelConfig {
  textModel: TextModelType;
  imageModel: ImageModelType;
  name: string;
  description: string;
}

export type PageNumberStyle = 'standard' | 'roman' | 'chapter-page' | 'none';

export interface TypographyConfig {
  titleFont: string;
  bodyFont: string;
  titleSize: number;
  bodySize: number;
  pageNumberStyle: PageNumberStyle;
}
