export const pdfPasswordRequiredCode = 'pdf-password-required';
export const pdfCertificateRequiredCode = 'pdf-certificate-required';
export const pdfExternalXrefRequiredCode = 'pdf-external-xref-required';
export const pdfExternalXrefFileLimit = 16 * 1024 * 1024;
export const pdfExternalXrefName = /^[A-Za-z0-9][A-Za-z0-9_.-]{0,254}$/u;
export const officePasswordRequiredCode = 'office-password-required';
export const pdfAccessPermissions = ['print', 'printHigh', 'copy', 'content', 'annotations', 'form', 'assembly'] as const;
export type PdfAccessPermission = typeof pdfAccessPermissions[number];
