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
const publications = {
  'harbour-saddle-booklet': [
    ['Front cover / 200 gsm', 'Quayside edition', 'Four pages for the waterfront information point.',
      'Finishing', 'Fold once and saddle stitch the centre spread.'],
    ['Inside front / 120 gsm', 'East Quay', 'Start at the public dock beside the ticket office.',
      'Walking route', 'Follow the water to the first footbridge.'],
    ['Inside back / 120 gsm', 'Old basin', 'Turn left and stay beside the granite wall.',
      'Return', 'Come back along the same marked harbour path.'],
    ['Back cover / 200 gsm', 'Receiving desk', 'Sample Harbour Library, attention Receiving.',
      'Print quantity', '80 folded and saddle-stitched booklets.'],
  ],
  'harbour-side-stitched-field-guide': [
    ['Front / side stitched', 'Before departure', 'Check the access gates at the west basin.',
      'Binding margin', 'Allow two staples inside the marked left edge.'],
    ['Back / side stitched', 'Record findings', 'Mark any loose panels along the walking route.',
      'Distribution', 'Supply 35 finished duplex copies to Receiving.'],
  ],
  'harbour-punched-reference': [
    ['Single-sided / punched', 'Weather board', 'Check wind and tide notices before opening.',
      'Finishing', 'Two left-edge holes for the desk ring binder.', 'Print quantity', '24 sheets on 170 gsm neutral white stock.'],
  ],
};
const directions = {
  AssemblyItem: ['Lock the printed support into the rear slots.', 'Two fastening tabs at the bottom of the display support.'],
  BindIn: ['Glue the insert inside the left-hand cover.', 'Leave the left edge clear for the narrow glue strip.'],
  BlowIn: ['Slip the update card loosely inside the front cover.', 'The evening harbour walk now leaves at 18:30.'],
  StickOn: ['Affix the separately printed label in the front panel.', 'A gift from the Harbour Visitor Centre.'],
};

const text = (value, x, y, size, bold = false, color = '.11 .17 .22 rg') =>
  [color, 'BT', bold ? '/F2' : '/F1', size, 'Tf', x, y, 'Td', '(' + value.replace(/[\\()]/gu, '\\$&') + ') Tj ET'].join(' ');

function wrap(description, limit) {
  const lines = [];
  for (const word of description.split(' ')) {
    if (!lines.length || lines.at(-1).length + word.length + 1 > limit) lines.push(word);
    else lines[lines.length - 1] += ' ' + word;
  }
  return lines;
}

function insert([width, height], title, [instruction, detail]) {
  const x = width >= 220 ? 21 : 13, line = width - x * 2;
  const h = Math.max(37, Math.min(68, Math.round(height / 5))), top = height - h;
  const size = height < 150 ? 8 : 11, max = Math.floor(line / (size * .51));
  const content = [
    '1 g 0 0 ' + width + ' ' + height + ' re f', '.15 .34 .44 rg 0 ' + top + ' ' + width + ' ' + h + ' re f',
    text('SEPARATE PRINTED COMPONENT', x, height - 13, 7, true, '1 g'),
    text(title, x, top + 11, Math.min(20, Math.floor(line / (title.length * .6))), true, '1 g'),
    '.89 .92 .94 rg ' + x + ' ' + (top - 6) + ' ' + line + ' 1 re f',
  ];
  let y = top - 21;
  for (const [heading, paragraph] of [['Printed face', detail], ['Finishing instruction', instruction]]) {
    content.push(text(heading, x, y, size + 1, true));
    y -= size + 4;
    for (const row of wrap(paragraph, max)) {
      content.push(text(row, x, y, size));
      y -= size + 3;
    }
    if (height < 150) break;
    y -= 9;
  }
  content.push(text('Harbour Visitor Centre', x, 8, 7, false, '.35 g'));
  return content.join('\n');
}

export function artwork({ assembly, pageTitles }, id, index, dimensions, printer) {
  const title = pageTitles[index];
  if (assembly && index === 1) return insert(dimensions, title, directions[assembly]);
  const [role, ...rows] = assembly ? ['Finished container face', 'Harbour Visitor Centre',
    'Original printed face of the assembly container.', 'Assembly instruction', directions[assembly][0]] : publications[id][index];
  const pages = pageTitles.length;
  const accent = assembly ? '.15 .34 .44' : pages === 4 ? '.10 .36 .38' : pages === 2 ? '.24 .30 .45' : '.29 .36 .25';
  const content = [
    '1 g 0 0 420 595 re f', accent + ' rg 0 500 420 95 re f',
    text(role.toUpperCase(), 40, 557, 11, true, '1 g'), text(title, 40, 519, 23, true, '1 g'),
    '.89 .92 .94 rg 40 478 340 2 re f',
  ];
  for (let i = 0; i < rows.length; i += 2) {
    const y = 438 - 63 * (i / 2);
    content.push(text(rows[i], 40, y, 15, true), text(rows[i + 1], 40, y - 24, 12));
  }
  if (assembly) content.push(text('Harbour edition / ' + role, 40, 99, 10, true));
  else if (pages === 4) content.push('.18 .49 .54 rg 40 107 340 53 re f', text('Edition A / dockside routes', 56, 129, 15, true, '1 g'));
  else if (pages === 2) content.push('.13 .22 .29 RG 1.4 w 17 95 m 17 455 l S 11 196 m 23 196 l S 11 340 m 23 340 l S');
  else content.push('.19 .35 .46 RG 1.4 w 10 183 14 14 re S 10 410 14 14 re S');
  content.push('.89 .92 .94 rg 40 43 340 1 re f', text(printer + ' production proof', 40, 27, 9, false, '.36 g'),
    text(String(index + 1).padStart(2, '0'), 366, 27, 9, true, '.36 g'));
  return content.join('\n');
}
