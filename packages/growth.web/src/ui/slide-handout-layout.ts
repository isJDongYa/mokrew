// The paper and the handout master use the same slots, including empty
// slots on the last sheet. A portrait or landscape slide fits either axis.
export function configureHandoutGrid(grid: HTMLElement, count: number, width: number, height: number, order: unknown = 'row') {
  const columns = count >= 9 ? 3 : count >= 4 ? 2 : 1;
  const rows = Math.ceil(count / columns);
  grid.dataset.handoutCount = String(count);
  grid.style.gridAutoFlow = order === 'column' ? 'column' : 'row';
  grid.style.gridTemplateColumns = 'repeat(' + columns + ', minmax(0, 1fr))';
  grid.style.gridTemplateRows = 'repeat(' + rows + ', minmax(0, 1fr))';
  grid.style.setProperty('--slot-aspect', String(width / height / rows));
  grid.style.setProperty('--slot-gaps', String((rows - 1) * 8) + 'px');
}
