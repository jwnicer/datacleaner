export function parseCsv(csvText: string): { header: string[], data: Record<string, any>[] } {
  const rows = csvText.trim().split(/\r?\n/);
  if (rows.length === 0) {
    return { header: [], data: [] };
  }
  const header = rows.shift()!.split(',');
  const data = rows.map(rowStr => {
    const values = rowStr.split(',');
    return header.reduce((obj, key, index) => {
      const value = values[index] !== undefined ? values[index].trim() : '';
      obj[key.trim()] = value;
      return obj;
    }, {} as Record<string, any>);
  });
  return { header: header.map(h => h.trim()), data };
}

export function exportToCsv(data: Record<string, any>[], headers: string[]) {
    const csvRows = [];
    csvRows.push(headers.join(','));

    for (const row of data) {
        const values = headers.map(header => {
            const escaped = ('' + row[header]).replace(/"/g, '""');
            return `"${escaped}"`;
        });
        csvRows.push(values.join(','));
    }

    const csvString = csvRows.join('\n');
    const blob = new Blob([csvString], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.setAttribute('href', url);
    link.setAttribute('download', 'cleaned_data.csv');
    link.style.visibility = 'hidden';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
}
