/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
// Minimal control for omission of inherited /Resources and CFF glyph-name selection.
export const fixture='pdf-core-mokrew-k223-standard-20261215-ff27.pdf';
export function standardFixture() {
  const content='BT /R 11 Tf 20 120 Td (ill) Tj /B 14 Tf 0 -22 Td (Bold) Tj /T 12 Tf 0 -24 Td (Tall) Tj ET\n';
  const objects=[
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 /MediaBox [0 0 180 152] >>',
    '<< /Type /Page /Parent 2 0 R /Resources << /Font << /R 6 0 R /B 7 0 R /T 8 0 R >> >> /Contents 5 0 R >>',
    '<< /Type /Page /Parent 2 0 R >>',
    '<< /Length '+content.length+' >>\nstream\n'+content+'endstream',
    ...['Helvetica','Helvetica-Bold','Times-Roman'].map(face=>'<< /Type /Font /Subtype /Type1 /BaseFont /'+face+' >>'),
  ];
  let pdf='%PDF-1.4\n',xref='xref\n0 '+(objects.length+1)+'\n0000000000 65535 f \n';
  for(const [i,object] of objects.entries()){
    xref+=String(pdf.length).padStart(10,'0')+' 00000 n \n';
    pdf+=(i+1)+' 0 obj\n'+object+'\nendobj\n';
  }
  return Buffer.from(pdf+xref+'trailer\n<< /Root 1 0 R /Size '+(objects.length+1)+' >>\nstartxref\n'+pdf.length+'\n%%EOF\n');
}
