export const MAX_FILE_BYTES = 5 * 1024 * 1024;
// Graph requires fragments to be multiples of 320 KiB except the final fragment.
export const FILE_CHUNK_BYTES = 10 * 320 * 1024;
export const FILE_TYPES: readonly string[] = ['application/pdf', 'image/jpeg', 'image/png'];
export const UPLOAD_KEY = /^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i;
export const DOCUMENT_KEY = /^doc-[A-Za-z0-9_-]{1,250}$/;
