function parseCSV(input) {
  const rows = [];
  let row = [];
  let value = '';
  let quoted = false;
  let closed = false;
  const source = input.replace(/^\uFEFF/, '');
  for (let index = 0; index < source.length; index++) {
    const char = source[index];
    if (quoted) {
      if (char !== '"') value += char;
      else if (source[index + 1] === '"') {
        value += '"';
        index++;
      } else {
        quoted = false;
        closed = true;
      }
    } else if ([',', '\r', '\n'].includes(char)) {
      row.push(value);
      value = '';
      closed = false;
      if (char !== ',') {
        rows.push(row);
        row = [];
        if (char === '\r' && source[index + 1] === '\n') index++;
      }
    } else if (char === '"' && !value && !closed) {
      quoted = true;
    } else {
      if (closed || char === '"') throw new Error('Unexpected text around a quoted field.');
      value += char;
    }
  }
  if (quoted) throw new Error('A quoted field is missing its closing quote.');
  if (row.length || value || closed) rows.push([...row, value]);
  if (!rows.some(cells => cells.some(cell => cell.trim()))) throw new Error('The CSV has no data.');
  return rows;
}
