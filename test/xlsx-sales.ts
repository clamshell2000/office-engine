import { rows, type BookSpec } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

/** a sheet `Data` with the table `Sales` in A1:D6 (Amount computed), totals of it beside and on `Summary` */
export function sales({ totals = false, more = '' }: { totals?: boolean; more?: string } = {}): BookSpec {
  const data = [['Item', 'Qty', 'Price', 'Amount'], ...[['pen', 2, 10], ['ink', 3, 20], ['pad', 4, 30], ['cap', 5, 40], ['bag', 6, 100]].map(([item, q, p]) => [item as string, q as number, p as number, { f: `Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]`, v: (q as number) * (p as number) }])]
  const total = totals ? rows([['Total', null, null, { f: 'SUBTOTAL(109,Sales[Amount])', v: 1000 }]], 6) : ''
  const table =
    `<table xmlns="${NS}" id="1" name="Sales" displayName="Sales" ref="A1:D${totals ? 7 : 6}"${totals ? ' totalsRowCount="1"' : ''}><autoFilter ref="A1:D6"/><tableColumns count="4">` +
    ['Item', 'Qty', 'Price'].map((c, i) => `<tableColumn id="${i + 1}" name="${c}"/>`).join('') +
    `<tableColumn id="4" name="Amount"${totals ? ' totalsRowFunction="sum"' : ''}><calculatedColumnFormula>Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]</calculatedColumnFormula></tableColumn></tableColumns></table>`
  return {
    sheets: [
      { name: 'Data', rows: rows(data) + total + (totals ? '' : rows([[null, null, null, null, null, { f: 'SUM(Sales[Amount])' }]], 7)), tail: `${more}<tableParts count="1"><tablePart r:id="rId1"/></tableParts>` },
      { name: 'Summary', rows: rows([[{ f: 'SUM(Sales[Amount])' }, { f: 'SUM(Data!D2:D6)' }, { f: 'Data!A2' }]]) },
    ],
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
      'xl/tables/table1.xml': table,
    },
  }
}
