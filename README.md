# AI-Power BI-3D Kinetic (Power BI Custom Visual)

A 3D kinetic Power BI custom visual for storytelling across product, market, stock, sales, and margin.

## Files
- `dist/AIPowerBI3DKineticV3.3.1.0.0.pbiviz` - visual package (import into Power BI Desktop)
- `sample-data/AI-PowerBI-3D-Sample-Data.xlsx` - sample dataset (one sheet)

## Quick start
1. Download the `.pbiviz` file from Releases.
2. In Power BI Desktop: **Visualizations** > **...** > **Import a visual from a file**.
3. Load `AI-PowerBI-3D-Sample-Data.xlsx` (sheet: `Data`).
4. Map fields:

| Visual field | Sample column |
|---|---|
| Product (Category / Brand) | Product |
| Market / Channel (Country) | Market |
| Stock on Hand | StockOnHand |
| Reserved Quantity | ReservedQty |
| Sales Amount | SalesAmount |
| Gross Margin | GrossMargin |
| Year | Year |
| Month | Month |

## Data notes
- `SalesAmount` and `GrossMargin` are numeric (sum).
- `StockOnHand` and `ReservedQty` are numeric (sum).
- `Year` and `Month` are used by the built-in time filter panel.

## Author
Mohamed Elrify (https://www.linkedin.com/in/mohamed-elrify/)
