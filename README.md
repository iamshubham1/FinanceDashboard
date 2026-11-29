# Finance Dashboard -- Excel VSTO Add-in

## 1. Overview

Finance Dashboard is an Excel VSTO add-in. It reads financial
observations and metric definitions from an Excel workbook, applies
filters selected in a WPF task pane, calculates monthly or quarterly
results, and writes a result table and chart to the `Dashboard`
worksheet.

The add-in uses C#, .NET Framework 4.8, Excel Interop, WPF, Windows
Forms hosting, MVVM, and dependency injection.

## 2. Workbook structure

The workbook must contain these worksheets:

  -----------------------------------------------------------------------
  Worksheet                           Purpose
  ----------------------------------- -----------------------------------
  `Financials`                        Source observations by segment,
                                      country, metric, and month

  `Metrics`                           Metric metadata and calculation
                                      definitions

  `Dashboard`                         Generated output; source worksheets
                                      are not modified
  -----------------------------------------------------------------------

### Financials worksheet

The logical columns are:

-   `RowId`: source record identifier.
-   `Segment`: business segment.
-   `Country`: country.
-   `Metric`: financial metric.
-   Monthly columns: values such as `2023M01` through `2025M06`.
-   `Notes`: source notes.

A row represents a segment/country/metric combination. Its monthly
columns contain the observations for that combination.

### Metrics worksheet

The metadata includes:

-   `Metric`: source metric name.
-   `Display Name`: name shown to users.
-   `Shown as`: amount or percentage.
-   `Calculated from`: source metrics used by a derived metric.

For example, `CostToIncome` is derived from `Expenses` and `Revenue`.

## 3. Business segments

The workbook contains four segment labels:

  Segment       Dashboard meaning
  ------------- ------------------------------------
  `Corporate`   Include records labelled Corporate
  `Treasury`    Include records labelled Treasury
  `Wealth`      Include records labelled Wealth
  `Retail`      Include records labelled Retail

These labels are treated as categories for filtering and aggregation.
The supplied project information does not define the detailed business
activities or product boundaries of each segment. Do not infer a more
detailed business taxonomy without confirmation from the data owner.

Selecting `All` means no segment restriction is applied; records from
all four segments are eligible.

## 4. Countries and metrics

### Countries

The source data contains `India`, `UK`, and `USA`. Selecting one country
restricts records to that country. `All` includes all three.

### Metrics

  -----------------------------------------------------------------------
  Metric                  Meaning                 Calculation type
  ----------------------- ----------------------- -----------------------
  `Loans`                 Loans outstanding       Balance: use
                                                  end-of-period value

  `Revenue`               Revenue                 Flow: sum monthly
                                                  values in the period

  `Expenses`              Expenses                Flow: sum monthly
                                                  values in the period

  `CostToIncome`          Cost-to-income ratio    Derived percentage from
                                                  Expenses and Revenue
  -----------------------------------------------------------------------

Amounts are expressed in **USD thousands**. Cost-to-income is expressed
as a percentage.

## 5. Solution architecture

  -----------------------------------------------------------------------
  Project                             Responsibility
  ----------------------------------- -----------------------------------
  `FinanceDashboard.Core`             Domain models, enums, filters, and
                                      interfaces

  `FinanceDashboard.Infrastructure`   Excel data reader/repository and
                                      dashboard output writer

  `FinanceDashboard.UI`               WPF view, ViewModel, commands, and
                                      UI status/error properties

  `FinanceDashboard.AddIn`            VSTO startup/shutdown, Ribbon,
                                      task-pane hosting, and DI
                                      configuration

  `FinanceDashboard.Tests`            Automated tests
  -----------------------------------------------------------------------

Dependency direction:

-   Infrastructure depends on Core.
-   UI depends on Core.
-   AddIn composes the layers and depends on Core, Infrastructure, and
    UI.
-   Core does not depend on WPF, Excel Interop, or the AddIn project.

### Interfaces and dependency injection

Core defines these contracts:

-   `IFinancialDataRepository`: retrieves financial records and metric
    definitions.
-   `IFinancialCalculationService`: calculates results for a filter.
-   `IDashboardOutputWriter`: writes results to Excel.
-   `IDashboardController`: exposes the dashboard refresh operation to
    the UI.

`DashboardController` implements `IDashboardController`. The ViewModel
receives the interface through constructor injection; it does not need
to know the concrete controller class.

The dependency-injection container maps interfaces to implementations,
for example:

``` csharp
services.AddSingleton<IFinancialDataRepository, ExcelDataRepository>();
services.AddSingleton<IDashboardOutputWriter, ExcelDashboardWriter>();
services.AddSingleton<IFinancialCalculationService, FinancialCalculationService>();
services.AddSingleton<IDashboardController, DashboardController>();
services.AddSingleton<DashboardHostControl>();
```

The exact container configuration may also register the Excel workbook
provider and `ExcelWorkbookReader`.

### Request flow

1.  The user clicks the Excel Ribbon button to show or hide the task
    pane.
2.  The task pane hosts a WinForms `DashboardHostControl`.
3.  The host creates the WPF `DashboardView` and `DashboardViewModel`.
4.  The ViewModel receives `IDashboardController` through constructor
    injection.
5.  Clicking Generate Dashboard makes the ViewModel create a
    `DashboardFilter` and call `IDashboardController.RefreshDashboard`.
6.  The controller retrieves data and metric definitions from the
    repository.
7.  The calculation service creates period results.
8.  The output writer updates the `Dashboard` worksheet and chart.
9.  The ViewModel exposes success or error text for WPF binding.

The former `DashboardRequested` event-forwarding approach is removed.
`ThisAddIn` manages the VSTO lifecycle, DI container, and task pane; it
does not forward dashboard-generation requests.

## 6. Reading the source data

The Excel reader accesses the active workbook through the workbook
provider. The repository converts worksheet data into Core models:

-   Each financial row becomes a `FinancialRecord`.
-   Segment, country, and metric identify the record.
-   Monthly columns become date/value entries in `MonthlyValues`.
-   Blank cells are represented as missing (`null`) values, not zero.
-   Metric metadata becomes `MetricDefinition` objects.

Month headers are expected in the `yyyy'M'MM` format, such as `2025M06`.

**Active workbook requirement:** if the workbook provider uses
`Application.ActiveWorkbook`, the workbook containing `Financials`,
`Metrics`, and `Dashboard` must be active when Generate Dashboard is
clicked.

## 7. Filters and reporting periods

The filter model contains:

-   `SelectedMetric`
-   `SelectedSegment`
-   `SelectedCountry`
-   `SelectedPeriod`
-   `PeriodCount`
-   `SelectedChartType`

### Segment and country filters

A specific segment or country restricts the eligible records. `All`
means no restriction for that dimension.

### Monthly mode

Monthly mode returns the latest requested number of calendar months
based on the available source dates. For example, Monthly with 6 periods
returns six monthly points ending at the latest month represented in the
data.

### Quarterly mode

Calendar quarters are:

  Quarter   Months
  --------- -------------------
  Q1        January--March
  Q2        April--June
  Q3        July--September
  Q4        October--December

Quarterly mode returns the latest requested number of calendar quarters.
Flow metrics sum monthly observations inside each quarter. Balance
metrics use the quarter-end observation.

## 8. Financial calculation rules

### 8.1 Loans -- point-in-time balance

Loans outstanding is a balance at a point in time. Monthly balances must
not be added together.

-   Monthly result: use the value at the end of that month.
-   Quarterly result: use the value at the end of that quarter.

Example: if the January, February, and March balances are 100, 110, and
120 (USD thousands), the Q1 result is **120**, not 330.

### 8.2 Revenue -- flow

Revenue accumulates over a period. Add the available monthly
observations within that period.

Example: January = 100, February = 120, March = 130 (USD thousands):

`Q1 Revenue = 100 + 120 + 130 = 350 USD thousand`

Monthly mode displays each month's value. Quarterly mode sums the months
in each quarter.

### 8.3 Expenses -- flow

Expenses use the same period aggregation rule as Revenue.

Example: January = 40, February = 45, March = 50 (USD thousands):

`Q1 Expenses = 40 + 45 + 50 = 135 USD thousand`

### 8.4 Cost-to-income -- derived percentage

The general ratio is:

`Cost-to-income (%) = Expenses / Revenue × 100`

For a specific segment, the calculation aggregates Expenses and Revenue
for the selected country and period, then calculates:

`Period ratio (%) = Period Expenses total / Period Revenue total × 100`

Example: Expenses = 135 and Revenue = 350:

`135 / 350 × 100 = 38.57%`

The ratio is calculated from period totals, not by adding monthly
percentages.

#### Special rule when Segment = All

The implemented reporting rule for `All` segments is to calculate the
ratio separately for each segment and take the arithmetic average of the
segment ratios:

`All-segment ratio = (Corporate ratio + Treasury ratio + Wealth ratio + Retail ratio) / 4`

This is a deliberate exception to the aggregate ratio formula. The
required all-segment reference results match the arithmetic average of
segment-level ratios rather than total Expenses divided by total Revenue
across all segments.

A segment with no valid ratio should not be assumed to have a zero
ratio. Verify the implementation's treatment of unavailable segment
ratios (for example, whether they are excluded from the average).

## 9. Missing observations

Blank source cells represent missing observations, not zero.

Known examples in the supplied data description:

-   Treasury / UK / Expenses is blank for June 2025 because the month
    had not closed.
-   Wealth / India / Revenue is blank for February 2024 because a
    restatement was pending.

Rules and implications:

-   Do not add a blank as if it were zero.
-   Available nonblank observations can contribute to flow totals.
-   If no usable observations exist for a result, the result should be
    unavailable (`null`), not zero.
-   For a balance metric, use the required period-end observation. Do
    not silently carry a prior value forward unless that behavior is
    explicitly implemented.
-   For a ratio, numerator and denominator must be available and the
    denominator must not be zero.
-   A flow total based on only some months may be a partial-period
    total. Users should not mistake it for a complete period.

If completeness matters to users, consider adding a completeness
indicator to the dashboard output.

## 10. Reference acceptance examples

Amounts below are USD thousands unless shown as percentages.

### E1 -- Loans outstanding

Filter: Loans; Retail; All countries; Quarterly; 4 periods.

  Quarter     Expected
  --------- ----------
  Q3 2024      424,204
  Q4 2024      437,325
  Q1 2025      448,003
  Q2 2025      453,406

These are quarter-end balances, not sums of monthly balances.

### E2 -- Revenue

Filter: Revenue; All segments; India; Monthly; 6 periods.

  Month        Expected
  ---------- ----------
  Jan 2025       10,420
  Feb 2025        9,833
  Mar 2025        9,338
  Apr 2025       10,295
  May 2025       10,549
  Jun 2025       10,265

These are monthly flow values.

### E3 -- Cost-to-income: Treasury, India

Filter: CostToIncome; Treasury; India; Quarterly; 4 periods.

  Quarter     Expected
  --------- ----------
  Q3 2024        39.0%
  Q4 2024        31.2%
  Q1 2025        36.5%
  Q2 2025        37.4%

For a specific segment, use that segment's period Expenses total divided
by its period Revenue total.

### E4 -- Cost-to-income: All segments, India

Filter: CostToIncome; All segments; India; Quarterly; 4 periods.

  Quarter     Expected
  --------- ----------
  Q3 2024        57.0%
  Q4 2024        56.4%
  Q1 2025        57.5%
  Q2 2025        56.3%

These expected values use the arithmetic average of segment-level
ratios, not the ratio of combined Expenses to combined Revenue.

## 11. Dashboard output

The output writer updates the `Dashboard` worksheet with the selected
filters, calculated period results, and a chart. Supported chart types
are:

-   Column
-   Line
-   Area

The writer is intended to replace prior dashboard output and charts
while leaving `Financials` and `Metrics` unchanged.

## 12. Running the add-in

### 12.1 Prerequisites

Before running the project, make sure the development computer has:

- Windows.
- Microsoft Excel desktop installed.
- Visual Studio with the **.NET desktop development** workload.
- Visual Studio support for Office/SharePoint development and VSTO tooling.
- The VSTO runtime required by the installed Office/Visual Studio version.
- The .NET Framework 4.8 Developer Pack/Targeting Pack.
- Access to the project dependencies through NuGet restore.

> This is an Excel VSTO add-in, not a standalone executable. Run it from
> Visual Studio so VSTO can launch Excel and load the add-in.

### 12.2 Open the solution

1. Open Visual Studio.
2. Select **File → Open → Project/Solution**.
3. Browse to the repository root and open `FinanceDashboard.slnx`.
4. Wait for Visual Studio to load the projects and restore NuGet packages.
5. If package restore does not start automatically, right-click the
   solution and select **Restore NuGet Packages** (if available).

The solution contains these projects:

- `FinanceDashboard` — VSTO Excel add-in and startup project.
- `FinanceDashboard.Core` — domain models and calculation contracts.
- `FinanceDashboard.Infrastructure` — Excel reading and dashboard output.
- `FinanceDashboard.UI` — WPF task-pane interface.
- `FinanceDashboard.Tests` — automated tests.

### 12.3 Configure and build

1. In **Solution Explorer**, right-click the `FinanceDashboard` VSTO
   project (the project containing `ThisAddIn.cs`).
2. Select **Set as Startup Project**.
3. Select **Build → Build Solution** (or press `Ctrl+Shift+B`).
4. Resolve any build errors before starting the add-in.
5. Optionally run the automated tests from **Test → Run All Tests**.
   The test project can also be run with Visual Studio Test Explorer.

### 12.4 Prepare the Excel workbook

Create or open an Excel workbook containing worksheets with these exact
names:

- `Financials`
- `Metrics`
- `Dashboard`

The `Financials` and `Metrics` sheets must use the column layouts
described in [Workbook structure](#2-workbook-structure). The `Dashboard`
sheet is the output destination.

Save the workbook as an Excel workbook (`.xlsx` or another supported
Excel format). Keep the workbook open in the Excel instance launched by
Visual Studio. If the add-in reads `Application.ActiveWorkbook`, make
sure this workbook is active when you generate the dashboard.

### 12.5 Start Excel and use the dashboard

1. In Visual Studio, press **F5** or select **Debug → Start Debugging**.
2. Visual Studio should launch Excel with the Finance Dashboard add-in
   loaded.
3. Open the workbook prepared in the previous step in that Excel
   instance, if it is not already open.
4. Find the Finance Dashboard button on the Excel Ribbon.
5. Click the Ribbon button to show the Finance Dashboard task pane.
   The task pane is configured to start hidden; the Ribbon button toggles
   it between visible and hidden.
6. In the task pane, select:
   - Metric (for example, Revenue, Loans, Expenses, or CostToIncome).
   - Segment (a specific segment or All).
   - Country (a specific country or All).
   - Period type (Monthly or Quarterly).
   - Number of periods.
   - Chart type (Column, Line, or Area).
7. Click **Generate Dashboard**.
8. Review the generated results table and chart on the `Dashboard`
   worksheet. The source `Financials` and `Metrics` sheets should remain
   unchanged.

### 12.6 Stop debugging

When finished, close the Excel instance launched by Visual Studio or
select **Debug → Stop Debugging** in Visual Studio. Do not terminate
Excel while it is writing dashboard output.

### 12.7 Running outside Visual Studio

For normal use on another computer, the add-in must be deployed and
installed using an appropriate VSTO deployment process. Pressing F5 is
the development/debugging workflow; it is not a production installation
method. Deployment details depend on the Office environment, signing
certificate, and installation policy, so configure these with the
organization's approved process.


## 13. Troubleshooting

### Worksheet not found / Invalid index

Check that the active workbook contains worksheets named exactly
`Financials`, `Metrics`, and `Dashboard`. Ensure that this workbook is
active when generating the dashboard.

### Task pane does not appear

Check that the AddIn project is the startup project, the CustomTaskPane
is created at startup, and the Ribbon click handler calls the task-pane
toggle method.

### Generate Dashboard displays an error

The ViewModel catches exceptions from the controller call and exposes
the message through `ErrorMessage`. Check the displayed message,
workbook structure, and source data.

### Cost-to-income differs from expectation

Check the selected segment:

-   Specific segment: period Expenses total / period Revenue total.
-   All segments: arithmetic average of segment-level ratios.

### Period totals look unexpected

Check the metric's financial behavior:

-   Loans: end-of-period balance.
-   Revenue and Expenses: sum available monthly observations.

Also check missing source cells and partial periods.

## 14. Design principles

-   **Separation of concerns:** UI, calculations, Excel access, and
    add-in lifecycle are separated.
-   **Dependency inversion:** UI depends on `IDashboardController`, not
    `DashboardController`.
-   **Constructor injection:** required dependencies are supplied when
    objects are created.
-   **Testability:** Core interfaces allow business logic to be tested
    without Excel UI components.
-   **Source protection:** source worksheets are read; dashboard output
    is written separately.
-   **Financial semantics:** balance metrics, flow metrics, and derived
    ratios use different calculation rules.

## 15. Items to verify against the final source code

The project decisions above are documented, but these implementation
details should be checked in code and covered by tests before production
use:

1.  What happens when a Loans quarter-end observation is blank: blank
    result or a prior observation fallback?
2.  Whether the All-segment Cost-to-income average excludes segments
    with unavailable ratios.
3.  Whether a calendar period with missing months is returned as a
    partial flow total.
4.  Whether percentage formatting and chart labels are correct in the
    Excel output.
5.  Whether the active workbook provider always points to the intended
    workbook during generation.
