# Power BI Dashboard Guide — Superstore Sales Analysis

This guide walks you through building a **dynamic, one-page Power BI dashboard** from
`superstore.csv`, step by step. No previous Power BI experience is needed.

**What you will build**

- 4 KPI cards: Total Sales, Total Profit, Total Orders, Profit Margin
- 5 visuals: monthly sales trend (line), sales by category (bar), sales by region (donut),
  state-wise sales (map), top products (table)
- 4 slicers: Region, Category, Year, Segment
- Drill-down hierarchy: **Region -> State -> City**
- 5 core DAX measures (plus a few optional ones)

**Before you start**

- Install **Power BI Desktop** (free, Windows): https://powerbi.microsoft.com/desktop/
- Keep `superstore.csv` in the same folder as this guide. The file has 1,000 rows and 19 columns.
- The visuals are built on the table name **`Data`**. This name is used in every DAX formula,
  so do not skip the rename in Step 1.

---

## Step 1 — Load `superstore.csv` into Power BI

1. Open **Power BI Desktop** and close the welcome screen.
2. Go to **Home > Get data > Text/CSV**.
3. Select `superstore.csv` and click **Open**.
4. In the preview window, check that the first row is used as column headers
   (if not, click **Transform Data** and use **Home > Use First Row as Headers**).
5. Click **Transform Data** (not *Load*) so we can set data types first.

In the **Power Query Editor**:

6. In the **Query Settings** pane on the right, change the query **Name** from `superstore` to
   **`Data`** and press Enter.
7. If Power Query added a *Changed Type* step with the wrong types, delete that step and set the
   types manually using the table below (click the type icon at the left of each column header).

| Data type | Columns |
|---|---|
| **Date** | Order Date, Ship Date |
| **Whole Number** | Quantity |
| **Decimal Number** | Sales, Discount, Profit |
| **Text** | Order ID, Ship Mode, Customer ID, Customer Name, Segment, Country, City, State, Region, Product ID, Category, Sub-Category, Product Name |

> **Tip:** If `Order Date` / `Ship Date` show errors or import as text, click the type icon >
> **Using Locale...** > Data type: **Date**, Locale: **English (United States)**. The CSV uses
> `YYYY-MM-DD`, e.g. `2023-01-15`.

8. Check the bottom-left status bar: it should say **1000 rows** and **19 columns**.
   In **View > Column quality**, all columns should be 100% valid with 0% empty and 0% error.
9. Click **Close & Apply** on the Home tab. Power BI loads the table.
10. In the **Data** pane (right side), confirm the table is named **`Data`**.
    If it is not, right-click it > **Rename** > type `Data`.

### Optional: set geographic data categories (recommended for the map)

1. Click **Model view** in the left navigation bar.
2. Click the **State** column, then in the **Properties** pane set
   **Data category = State or Province**.
3. Select **City** > **Data category = City**.
4. Select **Country** > **Data category = Country/Region**.
5. Click **Report view** to return to the canvas.

---

## Step 2 — Add helper columns for time analysis

These calculated columns power the Year slicer, the monthly trend line and season filters.
Switch to **Table view** (left navigation bar), click **New column** on the Home tab, and paste
one formula at a time:

```dax
Year = YEAR(Data[Order Date])
```

```dax
Month Number = MONTH(Data[Order Date])
```

```dax
Month Name = FORMAT(Data[Order Date], "mmmm")
```

```dax
Year-Month = FORMAT(Data[Order Date], "yyyy-mm")
```

```dax
Season =
SWITCH(
    TRUE(),
    Data[Month Number] IN {12, 1, 2}, "Winter",
    Data[Month Number] IN {3, 4, 5}, "Spring",
    Data[Month Number] IN {6, 7, 8}, "Summer",
    "Autumn"
)
```

**Make Month Name sort correctly (optional but nice):**

1. Click the **Month Name** column.
2. Go to **Column tools > Sort by column > Month Number**.
   Now January, February, ... December sort in calendar order instead of alphabetically.

> **Why `Year-Month` as text?** The format `yyyy-mm` (e.g. `2025-12`) sorts alphabetically in
> correct date order, so the line chart needs no extra setup. The CSV runs Jan 2023 – Dec 2025,
> giving 36 monthly points.

---

## Step 3 — Create the DAX measures

Switch to **Report view**. In the **Data** pane, right-click the **`Data`** table >
**New measure**, and paste each formula into the formula bar. Press **Enter** after each one.

### Core measures (required)

The five measures requested for this project are:

```dax
Total Sales = SUM(Sales)
Total Profit = SUM(Profit)
Profit Margin = DIVIDE([Total Profit],[Total Sales])
Avg Discount = AVERAGE(Discount)
Total Orders = COUNTROWS(Data)
```

> **Important — Power BI syntax:** A measure must name the table it reads from. If you paste
> the short forms above literally, Power BI shows *"Couldn't find name 'Sales'"*. Use the
> table-qualified lines below — they are the exact same logic, ready to paste:

```dax
Total Sales = SUM(Data[Sales])
```

```dax
Total Profit = SUM(Data[Profit])
```

```dax
Profit Margin = DIVIDE([Total Profit], [Total Sales])
```

```dax
Avg Discount = AVERAGE(Data[Discount])
```

```dax
Total Orders = COUNTROWS(Data)
```

| Measure | What it calculates | Format in Power BI |
|---|---|---|
| **Total Sales** | Sum of the `Sales` column for the current filter context | Currency ($), 2 decimals |
| **Total Profit** | Sum of the `Profit` column | Currency ($), 2 decimals |
| **Profit Margin** | Total Profit divided by Total Sales; `DIVIDE` returns blank instead of an error if sales are zero | Percentage, 1 decimal |
| **Avg Discount** | Average discount rate as a decimal (e.g. 0.139 = 13.9%) | Percentage, 1 decimal |
| **Total Orders** | Counts rows; each row is one unique order in this dataset | Whole number, thousands separator |

To format a measure: click it in the Data pane, then use **Measure tools > Format** in the
ribbon (choose **Currency**, **Percentage**, or **Whole number**).

### Optional extra measures (useful for tooltips, cards and deeper analysis)

```dax
Total Customers = DISTINCTCOUNT(Data[Customer ID])
```

```dax
Loss-Making Orders = CALCULATE(COUNTROWS(Data), Data[Profit] < 0)
```

```dax
Sales Growth % =
VAR CurrentYear = SELECTEDVALUE(Data[Year])
VAR CurrentSales = [Total Sales]
VAR PreviousSales = CALCULATE([Total Sales], ALL(Data), Data[Year] = CurrentYear - 1)
RETURN DIVIDE(CurrentSales - PreviousSales, PreviousSales)
```

```dax
Profit per Order = DIVIDE([Total Profit], [Total Orders])
```

> `Sales Growth %` works with the `Year` helper column. Make sure no Year filter is applied when
> you read the total; use the Year slicer to see each year's growth (2024: +15.3%, 2025: +25.7%).

---

## Step 4 — Build the KPI cards

Click an empty area of the canvas, then in the **Visualizations** pane click the **Card** icon
(if you do not see it, click **Get more visuals**; the newer *Card (new)* visual works too — the
fields and formatting are the same).

1. **Card 1 — Total Sales**
   - Drag `[Total Sales]` into **Fields**.
   - Format pane > **Callout value**: font 28–32, bold; **Display units = None** so the exact
     value is shown; **Value decimal places = 2**.
   - Format pane > **General > Title**: type `Total Sales`, font 12, color grey, centered.
2. **Card 2 — Total Profit**: same steps with `[Total Profit]`, currency format, 2 decimals.
3. **Card 3 — Total Orders**: same steps with `[Total Orders]`, whole number, 0 decimals,
   **Display units = None**.
4. **Card 4 — Profit Margin**: same steps with `[Profit Margin]`, percentage format,
   1 decimal place (it should show **11.4%**).
5. Align the four cards in a single row across the top of the page:
   select all four (hold **Ctrl** and click each) > **Format > Align > Align top** and
   **Distribute horizontally**.
6. Style each card: **Effects > Background** white, **Border** rounded corners, **Shadow**
   subtle. On a light page background, white cards stand out cleanly.

> **Sanity check:** Before filtering, the cards should read **$493,855.04**, **$56,524.05**,
> **1,000**, and **11.4%**. When you click a region or year in a slicer later, all four values
> update automatically.

> **Optional mini cards:** Add a second smaller row with Total Customers (**160**) and
> Avg Discount (**13.9%**) to give more context.

---

## Step 5 — Build the visuals

Select the page background and set the page name to **Sales Overview** (double-click the page
tab at the bottom). In **Format > Canvas settings**, keep the default 16:9 size.

### 5.1 Line chart — Monthly Sales Trend

1. Insert a **Line chart** visual.
2. Drag `Year-Month` from `Data` into the **X-axis** well.
3. Drag `[Total Sales]` into the **Y-axis** well.
4. Format pane:
   - **Title**: `Monthly Sales Trend` (On).
   - **Visual > Lines > Stroke width**: 3; **Show markers**: On.
   - **X-axis**: font size 9–10; if the 36 labels look cramped, open **X-axis > Values** and set
     rotation, or use **Show items = every 3rd** if available in your version.
   - **Y-axis**: turn **Title** off; set **Display units = Thousands** ($10K, $20K...) for a clean axis.
   - **Gridlines**: horizontal only, light grey.
   - **Data labels**: optional (Off keeps the line readable).
5. Optional: add `[Total Profit]` as a second Y-axis series to compare sales and profit together.

**What it shows:** steady growth across 2023–2025 with a clear holiday spike every December
(peak: December 2025 at $26.3K) and a summer dip in June (lowest average month).

### 5.2 Bar chart — Sales by Category

1. Insert a **Clustered bar chart** (horizontal) or **Clustered column chart** (vertical).
2. **X-axis** (or Y-axis for the bar chart): `Category`.
3. **Y-axis** (or X-axis): `[Total Sales]`.
4. Optional: drag `[Total Profit]` into the values well as a second bar to compare sales vs profit.
5. Click the visual's **... (More options)** > **Sort axis > Total Sales > Descending**.
6. Format pane:
   - **Title**: `Sales by Category`.
   - **Data labels**: On, display units `Thousands` or `None`; font 10–11.
   - **Bars**: show rounding, pick one color (e.g. blue `#2563EB`) or keep the default palette.
   - **Y-axis**: Title off, gridlines light.
7. Optional: in **Format > Bars > Colors > Conditional formatting**, add a rule that colors
   Technology differently so the lower-margin category is easy to spot.

**What it shows:** Furniture sells the most ($223,472; 45.3%), then Technology ($185,081; 37.5%),
then Office Supplies ($85,301; 17.3%).

### 5.3 Donut chart — Sales by Region

1. Insert a **Donut chart** visual.
2. **Legend**: `Region`.
3. **Values**: `[Total Sales]`.
4. Format pane:
   - **Title**: `Sales by Region`.
   - **Detail labels**: On (click **...** next to it > **More options** if you need to expand).
     In the Detail labels settings, set **Label style = Category, percent of total** so each slice
     shows e.g. `West 31.8%`. If your version shows only one style option, keep **Values** on
     and enable **Legend** for the region names.
   - **Legend**: position Right or Bottom, font 10.
   - **Inner radius**: 55–65% gives a clean donut ring.
   - Optional: set fixed colors per region (West blue `#2563EB`, East teal `#0F766E`,
     Central orange `#D97706`, South red `#DC2626`).

**What it shows:** West leads with 31.8% of sales ($157,116), followed by East (23.8%),
Central (23.4%) and South (21.0%).

### 5.4 Map — State-wise Sales

Use the **Filled map** visual for a clear color-shaded US map. (The **Map** visual with bubbles
also works; see the note below.)

1. Insert a **Filled map** visual (Visualizations pane > globe icon with colored states).
2. Drag `State` into the **Location** well.
3. Drag `[Total Sales]` into the **Color saturation** well (or into **Tooltips** if you prefer
   a single shade; Color saturation makes high-sales states darker).
4. Optional: drag `[Total Profit]` into **Tooltips**.
5. Make sure the **State** column has Data category **State or Province** (Step 1). Power BI
   recognizes full state names like `California` and `New York`; the map is scoped to the
   United States because all rows have `Country = United States`.
6. Format pane:
   - **Title**: `State-wise Sales`.
   - **Legend**: On (color gradient scale), font 9–10.
   - **Map styles**: choose a light/grayscale base map so the colored states stand out.
   - **Borders**: turn state borders on for readability.
7. **If the map is blank or shows the whole world:** check your internet connection (the map
   visual uses Bing Maps), confirm the data category is *State or Province*, and add `Country`
   to the Location well alongside `State`. Your organization's admin settings may also need to
   allow map visuals.

> **Alternative — Bubble map:** Insert **Map** (globe icon), put `State` in **Location**,
> `[Total Sales]` in **Bubble size**, and `Product Name` or `State` in **Tooltips**. It shows
> the same data with sized dots instead of shaded states.

**What it shows:** California is the largest state market ($60,683; 12.3% of sales), followed by
New York ($41,810), Illinois ($35,679) and Texas ($33,231). The top 10 states generate 65.8% of
total sales.

### 5.5 Table — Top Products

1. Insert a **Table** visual (or **Matrix** if you want grouped totals).
2. Drag these fields into the **Columns** well in this order:
   - `Product Name`
   - `[Total Sales]`
   - `[Total Profit]`
   - `[Profit Margin]`
   - (optional) `[Avg Discount]`
3. Click the **Total Sales** column header once (or use the **...** menu) to sort **Descending**.
4. Apply the **Top 10** filter:
   - Open the **Filters** pane on the right side of the canvas.
   - Find **Product Name** in the *Filters on this visual* section and expand it.
   - Change **Filter type** to **Top N**.
   - Set **Show items = Top 10**, drag `[Total Sales]` into the **By value** box, click **Apply filter**.
   - Confirm the filter card reads `is Top 10 by Total Sales`.
5. Format pane:
   - **Title**: `Top 10 Products by Sales`.
   - **Grid > Vertical grid**: light grey, row padding 6–8.
   - **Column headers**: bold, 10–11 pt; **Values**: 10 pt.
   - **Totals**: turn the Total row **On** if you want the top-10 combined value; the words
     "Top 10" already limit the rows to 10, so the total is for those 10 products only.
   - Optional: set **Sales > Display units = Thousands** or keep the default full number;
     keep **Profit** in currency with negative values shown with a minus sign.
   - Optional: click **Profit** column header > **Conditional formatting > Font color** to
     color negative profit red (e.g. if value `< 0` then red `#DC2626`).
6. Add `[Avg Discount]` column only if you want to connect the table to the discount insight
   (high-discount products often have negative profit).

**What it shows:** The top 10 by sales, led by Herman Miller Aeron Chair ($53,243). Two of them
(Hoover Commercial Vacuum and Bevis Conference Table) have **negative profit**, which makes a
strong "sales do not equal profit" talking point for the dashboard.

---

## Step 6 — Add the slicers (filters)

You need four slicers: **Region, Category, Year, Segment**. Place them in a horizontal strip
between the KPI cards and the charts, or in a left sidebar.

For each one:

1. Insert a **Slicer** visual (Visualizations pane > **Slicer** icon, or **Insert > More visuals >
   Slicer**).
2. Drag the field from the `Data` table into the **Field** well.
3. Format pane > **Slicer settings > Options > Style**:
   - **Region**: style **Tile buttons** (horizontal layout) or **Dropdown**.
   - **Category**: style **Tile buttons** (three options) or **Dropdown**.
   - **Year**: style **Tile buttons** (2023, 2024, 2025) — use the helper column `Year`,
     not the raw date.
   - **Segment**: style **Tile buttons** or **Dropdown** (Consumer, Corporate, Home Office).
4. Format pane > **General**:
   - Title: On (`Region`, `Category`, `Year`, `Segment`), font 10–11, grey.
   - **Selection controls**: On (multi-select with Ctrl is enabled by default; users can select
     several regions or categories at once).
   - **Header**: leave the "Clear all selections" option on if your version has it.
5. Align the four slicers in order **Year | Region | Category | Segment** (or the order you
   prefer) and give them equal height.
6. **Check interactions:** select any slicer, then **Format > Edit interactions**. By default
   every slicer filters every card and chart (the chain/filter icon is selected on each visual).
   That is exactly what you want for a fully dynamic dashboard.

> **Tip — make Year genuinely dynamic:** The Year slicer filters on `Data[Year]`. Because all
> charts and cards use measures, every visual — line chart, bar chart, donut, map, table and
> KPIs — updates immediately when a slicer selection changes. To reset all filters at once,
> press **Ctrl + click** each selected tile, or insert a button (**Insert > Buttons > Reset**)
> and set its **Action** to clear all slicers (the wording is *Clear all slicers* or *Reset all
> slicers*, depending on your Power BI version).

> **Optional:** Add a **Month Name** or **Season** slicer later if you want; the helper columns
> already exist in `Data`.

---

## Step 7 — Create the Region -> State -> City drill-down

Drill-down works best on a **Matrix** or a **Clustered bar chart**, because all three levels
are plain text categories. (The map visual only takes one location hierarchy well, so we use a
matrix/bar visual for the full drill-down.)

1. Insert a **Matrix** visual and place it in a free area (for example, a bottom row spanning
   the page width).
2. In the **Visualizations** pane, add fields to the **Rows** well in this exact order:
   - `Region` (first)
   - `State` (second)
   - `City` (third)

   Power BI groups them into a single hierarchy named **`Region`** (or you can create a custom
   hierarchy first: right-click `Region` in the Data pane > **New hierarchy**, rename it
   `Geography`, then drag `State` and `City` into it under `Region`).
3. Drag `[Total Sales]` into the **Values** well. Optional: also add `[Total Profit]` and
   `[Profit Margin]`.
4. Format pane:
   - **Title**: `Drill Down: Region -> State -> City`.
   - **Row headers**: turn on **Stepped layout** (Format > Row headers > Options) so each
     level is indented clearly.
   - Set numbers: Sales currency with 0 decimals (or Thousands); Profit Margin as percentage.
   - Turn on subtotals if you want totals for each level (**Format > Subtotals**).
   - Apply alternating row colors under **Row headers > + / - icons** or **Values > Background color**.
5. **Turn on drill-down:** click once on the matrix, then in the visual header (top-right of the
   visual) click the **Drill down** icon (a single downward arrow). Hovering shows *"Drill down"*.
   The icon becomes highlighted when enabled.
6. **How to use it:**
   - With drill-down ON, **click a region row** (e.g. total row for West) to go down to the
     **State** level for that region.
   - Click a state row to go down to its **Cities**.
   - The breadcrumb at the top of the visual shows the path (e.g. `Region > West > State > California`).
   - Use the **Drill up** arrow in the header (up arrow) to go back one level, or the
     breadcrumb to jump back to the top.
   - Use the **+/- expand/collapse icons** next to rows to open one level inline without
     leaving the current view (turn on **Expand all down one level** from the header's double
     arrow if needed).
7. **Add from a bar chart (alternative):** Insert a **Clustered bar chart**, put `Region`, `State`
   and `City` into the **Y-axis** well in that order (creates the hierarchy automatically),
   add `[Total Sales]` to the X-axis, then turn on **Drill down** the same way. Clicking a bar
   drills to the next level.
8. **Optional drill-through page:** create a second page named `City Detail`, add visuals you
   want (e.g. a bar of sales by product in a city), then on the main page right-click a region
   row in the matrix > **Drill through > City Detail**. Power BI passes the selected
   Region/State/City context to the detail page automatically.

> **If the Drill down icon is greyed out:** the visual must contain a hierarchy or multiple
> fields in the same axis/rows well. Add `State` and `City` to the same **Rows** (matrix) or
> **Y-axis** (bar) well as `Region`, then click the Drill down icon. Drill-down is available on
> bar, column, line, area, pie, donut, treemap, funnel, scatter, map and matrix visuals; the
> plain **Table** visual does not support hierarchy drill-down — use **Matrix** instead.

**What it shows:** Start at the four regions, drill into West to see California, Washington,
Arizona, Colorado, Nevada, Oregon (etc.), then drill into California to see Los Angeles,
San Francisco, San Diego and San Jose. Totals roll up correctly at every level.

---

## Step 8 — Lay out the dashboard (16:9 page)

Use this grid as a starting point and adjust spacing so nothing overlaps:

```
+----------------------------------------------------------------------------------+
|  SUPERSTORE SALES ANALYSIS DASHBOARD          Jan 2023 - Dec 2025 | 1,000 orders |
|  West is most profitable (15.1% margin) | Above 20% discount orders lose money  |
|----------------------------------------------------------------------------------|
|  [ Total Sales ]   [ Total Profit ]   [ Total Orders ]   [ Profit Margin ]       |
|  $493,855.04       $56,524.05          1,000              11.4%                   |
|----------------------------------------------------------------------------------|
|  [ Year ]   [ Region ]   [ Category ]   [ Segment ]                             |
|----------------------------------------------------------------------------------|
|  Monthly Sales Trend (line, wide - approx. 70% width)   |  Sales by Category     |
|                                                         |  (bar, 30% width)      |
|----------------------------------------------------------------------------------|
|  Sales by Region (donut)  |  State-wise Sales (map)    |  Top 10 Products (table)|
|----------------------------------------------------------------------------------|
|  Drill Down: Region -> State -> City (matrix)                                    |
|----------------------------------------------------------------------------------+
```

**Figure sizes (approximate, for a default 1280 x 720 canvas)**

| Area | Height |
|---|---|
| Header text boxes | 50 px |
| KPI cards row | 95–110 px |
| Slicer strip | 70–80 px |
| Line chart / category bar | 190–210 px |
| Donut / map / table | 190–210 px |
| Drill-down matrix | 160–180 px (or move to a second page if it feels tight) |

**Polish checklist**

- **Title & subtitle:** Use **Insert > Text box**. Title: `Superstore Sales Analysis Dashboard`
  (20–24 pt, bold, dark navy `#1E293B`); subtitle: `Jan 2023 – Dec 2025 | 1,000 orders | Source:
  superstore.csv` (10–11 pt, grey `#64748B`). Add a one-line insight callout in accent color.
- **Page background:** **Format page > Canvas background** light grey `#F8FAFC`, so white
  visuals/cards lift off the page.
- **Visual titles:** every visual has a clear title, 12–13 pt bold, same color; turn borders On
  (rounded 8–12 px, light grey `#E2E8F0`); add subtle shadow; keep backgrounds white.
- **Colors:** stick to 4–5 colors across the whole report: Blue `#2563EB`, Teal `#0F766E`,
  Amber `#D97706`, Red `#DC2626` (negative profit/loss), Slate `#1E293B` (text), muted grey
  `#64748B`. Use **View > Themes > Customize current theme** to set this palette once so all
  visuals match automatically.
- **Consistent field formatting:** Sales/Profit as currency (`$`), Margin and Avg Discount as
  percentage with 1 decimal, Orders/Customers as whole numbers with thousands separator.
- **Alignment:** select visuals row by row > **Format > Align > Align top** and
  **Distribute horizontally**; keep equal gaps (8–12 px).
- **Check at actual size:** **View > Page view > Actual size**, and test every slicer
  selection to make sure no text is cut off.
- **Accessibility:** add **Alt text** to each visual (Format > General > Alt text) with a short
  description, e.g. "Line chart showing monthly sales rising to a December peak".

---

## Step 9 — Save, refresh and share

1. **Save:** **File > Save as** > name it `Superstore_Dashboard.pbix` and save it in the
   `Superstore Sales Analysis Dashboard` folder.
2. **Refresh after CSV updates:** if `superstore.csv` changes, click **Home > Refresh**.
   If you move the CSV, go to **File > Options and settings > Data source settings > Change
   Source**, point to the new file location, then **Refresh**.
3. **Check all slicers reset properly:** save the file with no slicer selections active so it
   opens showing the full 2023–2025 picture.
4. **Publish (optional):** **Home > Publish** > choose a workspace in Power BI Service. You can
   then view and share the live dashboard in a browser. For scheduled refresh in the service,
   install the on-premises data gateway or move the CSV to OneDrive/SharePoint and point Power
   BI to that location. The desktop `.pbix` file works fully offline.

---

## Step 10 — Quick verification checklist

Use this checklist after building the dashboard to confirm everything is dynamic and correct.

| Requirement | Where to check | Expected result (no filters) |
|---|---|---|
| KPI cards | Top row | Total Sales `$493,855.04`, Total Profit `$56,524.05`, Total Orders `1,000`, Profit Margin `11.4%` |
| Line chart — sales trend | Monthly Sales Trend | 36 points, Jan 2023 -> Dec 2025; highest point Dec 2025 (~$26.3K); dips around Jun |
| Bar chart — category | Sales by Category | Furniture `$223,472` > Technology `$185,081` > Office Supplies `$85,301` |
| Donut — region | Sales by Region | West 31.8%, East 23.8%, Central 23.4%, South 21.0% |
| Map — state-wise sales | Filled map | California darkest; New York, Illinois, Texas, Florida also strong |
| Table — top products | Top 10 Products | Starts with Herman Miller Aeron Chair (`$53,243`); exactly 10 rows; Hoover Vacuum and Bevis Conference Table show negative profit |
| Slicer — Region | Select `West` | Cards show West sales `$157,116.24`, profit `$23,756.89`, orders `290`, margin `15.1%`; every visual updates |
| Slicer — Category | Select `Technology` | Total Sales `$185,081.27`, margin `16.7%` |
| Slicer — Year | Select `2023` | Total Sales `$137,098.35`, profit `$18,164.35` |
| Slicer — Segment | Select `Consumer` | Total Sales `$236,192` (47.8% share) |
| Drill-down — Region > State > City | Matrix / bar with all three fields + drill down icon highlighted | Click a region -> shows its states; click a state -> shows its cities; Drill up returns |
| DAX measures | Data pane > expand `Data` | `Total Sales`, `Total Profit`, `Profit Margin`, `Avg Discount`, `Total Orders` all present with calculator icons |

---

## Troubleshooting

| Problem | Cause and fix |
|---|---|
| Measure error: *Couldn't find name 'Sales'* | Power BI measures need the table name. Use `SUM(Data[Sales])` etc. and make sure the table is renamed to `Data`. |
| Date columns show errors / `Year` column fails | Change `Order Date` and `Ship Date` to type **Date** in Power Query using locale **English (United States)**. |
| `Profit Margin` shows `0.11` instead of `11.4%` | Select the measure and change the format to **Percentage** with 1 decimal place (Measure tools > Format). |
| Map is blank, points to the ocean, or shows the world | Set Data category for `State` to **State or Province** and `Country` to **Country/Region**; add `Country` to Location; check internet connection for Bing Maps. |
| Top products table shows all products | Sorting is not enough — add a **Top N** filter on `Product Name` (Top 10 by `[Total Sales]`) in the Filters pane. |
| Drill down icon is grey / does nothing | Use a **Matrix** or bar chart with `Region`, `State`, `City` in the **same** Rows/Axis well; click the **Drill down** arrow in the header to enable it before clicking a row. The plain Table visual does not support drill-down. |
| Slicer filters some visuals but not others | Select the slicer > **Format > Edit interactions** > set each visual to **Filter** (funnel icon). |
| Year slicer shows every date | Use the helper column `Year` (not `Order Date`) in the slicer. |
| `Year-Month` axis is out of order | It should already sort as `yyyy-mm` text; check that the column type is **Text**, not Date. |
| Quarter/Date hierarchy appears when dragging a date | Delete the auto date hierarchy from the field well and use the helper columns (`Year-Month`, `Year`). |
| `Avg Discount` looks like `0.14` in a card | Format as **Percentage**, 1 decimal place (by default `Discount` is stored as a decimal like `0.15` = 15%). |

---

## Optional bonus page — Discount vs Profit

The Python analysis shows that discounts above 20% lose money on average. If you want to
explore that in Power BI as well, add a second page named **Discount Analysis**:

1. Insert a **Scatter chart**.
2. **Values / Details**: `Order ID` (or `Product Name` if you prefer product-level averages).
3. **X-axis**: `Discount`.
4. **Y-axis**: `Profit`.
5. **Legend**: `Category` or `Region` (optional).
6. Add a **Card** with `[Avg Discount]` and a **Table** with `Product Name`, `[Avg Discount]`,
   `[Total Sales]`, `[Total Profit]` filtered to Top N by average discount, or a bar chart of
   `[Total Profit]` by `Product Name` to highlight the loss-making products.
7. Add the slicers `Region`, `Category`, `Year`, `Segment` again (or use **Format > Edit
   interactions**) so the bonus page is dynamic as well.

**The takeaway to add as a text box:** *Profit = Sales − Cost. A discount lowers Sales while the
cost stays the same. At 0–10% discount the average profit margin is +24.6%; above 20% it turns
negative. Cap discounts below ~20% (or adjust them product by product) to protect profit.*
