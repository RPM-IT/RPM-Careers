type ChunkResponse = {
 error?: string;
 nextOffset?: number;
 file?: {key: string; name: string; type: string; size: number};
};

export function uploadChunk(key: string, offset: number, chunk: Blob, onProgress: (loaded: number) => void) {
 return new Promise<ChunkResponse>((resolve, reject) => {
  const request = new XMLHttpRequest();
  request.upload.addEventListener('progress', event => onProgress(event.loaded));
  request.upload.addEventListener('load', () => onProgress(chunk.size));
  request.addEventListener('load', () => {
   const body = request.response as ChunkResponse | null;
   if (request.status >= 200 && request.status < 300 && body) resolve(body);
   else reject(new Error(body?.error || 'อัปโหลดไม่สำเร็จ'));
  });
  request.addEventListener('error', () => reject(new Error('อัปโหลดไม่สำเร็จ')));
  request.addEventListener('abort', () => reject(new Error('อัปโหลดไม่สำเร็จ')));
  request.addEventListener('timeout', () => reject(new Error('การอัปโหลดใช้เวลานานเกินไป กรุณาเลือกไฟล์ใหม่')));
  request.open('POST', '/api/files?key='+encodeURIComponent(key)+'&offset='+offset);
  request.responseType = 'json';
  request.timeout = 90_000;
  request.setRequestHeader('Content-Type', 'application/octet-stream');
  request.send(chunk);
 });
}
