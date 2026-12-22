import { type Cell, type CellValue, writeXlsx } from "../../../src/index.ts"

const orders = `Order;Date;Customer;Postcode;Items;Total
KS-1041;2026-12-18;Ada Moreno;01085;3;43.5
KS-1042;2026-12-18;Jonas Weber;10115;1;38
KS-1043;2026-12-19;;34710;2;44
KS-1044;2026-12-21;Leyla Kaya;06420;two;29
KS-1045;2026-12-22;Tom Baker;94110;6;117
KS-1046;2026-12-22;Mina Park;04524;4;78`

const products = `<catalog>
  <product sku="KS-01"><name>Breakfast cup</name><price currency="EUR">14.50</price><stock>48</stock></product>
  <product sku="KS-02"><name>Dinner plate</name><price currency="EUR">22.00</price><stock>36</stock></product>
  <product sku="KS-03"><name>Serving bowl</name><price currency="EUR">38.00</price><stock>12</stock></product>
  <product sku="KS-04"><name>Milk jug</name><price currency="EUR">19.50</price><stock>20</stock></product>
</catalog>`

const customers = JSON.stringify(
  [
    {
      name: "Ada Moreno",
      since: "2024-03-02",
      address: { city: "Westfield", postcode: "01085" },
      likes: ["cups", "jugs"],
    },
    {
      name: "Jonas Weber",
      since: "2025-06-14",
      address: { city: "Berlin", postcode: "10115" },
      likes: ["bowls"],
    },
    {
      name: "Leyla Kaya",
      since: "2025-11-30",
      address: { city: "Ankara", postcode: "06420" },
      likes: ["plates", "cups"],
    },
  ],
  null,
  2,
)

const parcels = `<table>
  <thead><tr><th>Parcel</th><th>Up to kg</th><th>Price</th></tr></thead>
  <tbody>
    <tr><td>Small</td><td>2</td><td>4.9</td></tr>
    <tr><td>Medium</td><td>5</td><td>6.9</td></tr>
    <tr><td>Large</td><td>10</td><td>9.9</td></tr>
  </tbody>
</table>`

const money = "$#,##0.00"

function stock() {
  const goods: [name: string, made: number, price: number, onSale: boolean][] = [
    ["Breakfast cup", 48, 14.5, true],
    ["Dinner plate", 36, 22, true],
    ["Serving bowl", 12, 38, false],
    ["Milk jug", 20, 19.5, true],
  ]
  const cells = new Map<string, Partial<Cell>>()
  goods.forEach(([, made, price], i) => {
    const row = i + 1
    cells.set(`${row},2`, { value: price, style: { numFmt: money } })
    cells.set(`${row},3`, {
      value: made * price,
      formula: `B${row + 1}*C${row + 1}`,
      formulaResult: made * price,
      style: { numFmt: money },
    })
  })
  const made = goods.reduce((sum, [, count]) => sum + count, 0)
  const worth = goods.reduce((sum, [, count, price]) => sum + count * price, 0)
  cells.set("5,1", { value: made, formula: "SUM(B2:B5)", formulaResult: made })
  cells.set("5,3", {
    value: worth,
    formula: "SUM(D2:D5)",
    formulaResult: worth,
    style: { numFmt: money },
  })
  const rows: CellValue[][] = [
    ["Item", "Made", "Price", "Worth", "On sale"],
    ...goods.map(([name, count, price, onSale]) => [name, count, price, count * price, onSale]),
    ["Total", made, null, worth, null],
  ]
  return writeXlsx({
    sheets: [
      { name: "Stock", rows, cells },
      {
        name: "Suppliers",
        rows: [
          ["Supplier", "Material", "Days"],
          ["Westerwald Clay", "Stoneware", 9],
          ["Glaze House", "Tin glaze", 5],
        ],
      },
      {
        name: "Costs",
        hidden: true,
        rows: [
          ["Item", "Cost"],
          ["Breakfast cup", 5.2],
          ["Dinner plate", 8.1],
        ],
      },
    ],
  })
}

export const samples: Record<string, () => string | Promise<Uint8Array>> = {
  "orders.csv": () => orders,
  "stock.xlsx": stock,
  "products.xml": () => products,
  "customers.json": () => customers,
  "parcels.html": () => parcels,
}

export const sales = () =>
  writeXlsx({
    sheets: [
      {
        name: "Sales",
        rows: [
          ["Month", "Cups", "Plates"],
          ["Jul", 31, 18],
          ["Aug", 27, 22],
          ["Sep", 48, 20],
          ["Oct", 60, 31],
          ["Nov", 74, 44],
          ["Dec", 92, 57],
        ],
        charts: [
          {
            type: "column",
            title: "Pieces sold",
            series: [
              { name: "Cups", values: "B2:B7", categories: "A2:A7", color: "04704E" },
              { name: "Plates", values: "C2:C7", categories: "A2:A7", color: "F4B93A" },
            ],
            anchor: { from: { row: 1, col: 4 } },
          },
        ],
      },
    ],
  })
