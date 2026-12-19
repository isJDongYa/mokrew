export function downloadSheetCopy(filename:string,base64:string) {
  const data=Uint8Array.from(atob(base64),ch=>ch.charCodeAt(0));
  const url=URL.createObjectURL(new Blob([data],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
  const link=document.createElement('a');
  link.download=filename;
  link.href=url;
  link.click();
  window.setTimeout(()=>URL.revokeObjectURL(url),30000);
}
