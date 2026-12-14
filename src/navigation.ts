import type { Location } from 'react-router-dom';

export const NEW_BOOK_PATH = '/book/new/settings';

export const withBook = (bookName: string | null | undefined, suffix: string) =>
  `${bookName ? `/book/${encodeURIComponent(bookName)}` : ''}${suffix}`;

export const bookHome = (bookName?: string | null) => withBook(bookName, '') || '/';

export const flowState = (location: Location) => ({ flowOrigin: location.key });
