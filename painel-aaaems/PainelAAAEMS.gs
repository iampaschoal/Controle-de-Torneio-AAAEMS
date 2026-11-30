const PAINEL_AAAEMS_PLANILHA = '1G3-OqP4BSTNvpS4NjiQsOdgTJY23oBcQNgQ6TwlUCSA';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('AAAEMS | Painel esportivo')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getPainelAAAEMS() {
  const file = SpreadsheetApp.openById(PAINEL_AAAEMS_PLANILHA);
  const read = (tab, range) => file.getSheetByName(tab).getRange(range).getDisplayValues();
  const teams = read('Atléticas', 'A5:E104')
    .filter(([id, name, , , status]) => id && name && status === 'Ativa')
    .map(([id, name, short]) => ({ id, name: name.trim(), short }));
  const standings = read('Cenário Atual', 'A5:D104')
    .filter(row => row[3])
    .map(([rank, name, points, id]) => ({ rank, name, points, id }));
  const sports = read('Configurações', 'A20:G38')
    .filter(row => row[0] && row[3].toUpperCase() === 'TRUE')
    .map(([name, group, format]) => {
      const tab = file.getSheetByName(name);
      const hasBracket = tab && tab.getMaxColumns() >= 40 &&
        tab.getRange('AA1').getDisplayValue() === 'AAAEMS_CHAVE_V1';
      const rows = hasBracket ? tab.getRange('AA5:AN20').getDisplayValues() : [];
      const games = rows.filter(row => row[0])
        .map(([code, phase, , a, b, aId, bId, winner, , , , type, state]) =>
          ({ code, phase, a, b, aId, bId, winner, type, state }));
      return { name, group, format, sheet: tab ? tab.getSheetId() : null, games };
    });
  return {
    updatedAt: new Date().toISOString(),
    teams,
    current: read('Cenário Atual', 'A3')[0][0],
    standings,
    sports
  };
}
