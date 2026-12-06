/** 만든 파일을 내려받게 한다(브라우저 다운로드) */
export function saveBlob(blob: Blob, name: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

/** 파일 이름에 못 쓰는 글자 바꾸기 */
export function safeFileName(s: string): string {
  return s.replace(/[\\/:*?"<>|#%]/g, '_').replace(/\s+/g, ' ').trim();
}

export const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
