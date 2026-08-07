# CashCast

**CashCast** is a macro-enabled Excel workbook for forecasting personal or household cash flow.

Instead of asking only:

> **"On average, do I make more than I spend?"**

CashCast also asks:

> **"When the bill is due, will the money actually be in the account?"**

CashCast builds a **day-by-day cash-flow forecast** from your income schedule, recurring obligations, and a known bank balance so you can see when money comes in, when it goes out, and what your projected balance will be along the way.

![CashCast Budget Summary with synthetic data](images/budget-summary.png)

*CashCast Budget Summary using synthetic data.*

## Features

- Day-by-day cash-flow forecasting
- Multiple income sources and recurring obligations
- Weekly, biweekly, semimonthly, monthly, quarterly, annual, and other supported schedules
- Forecasts beginning from a known bank balance on a specific date
- Partial-year and future-year forecasting
- Projected running balances and low-balance visibility
- Normalized monthly and annual planning figures
- Validation and reconciliation checks
- Separate configuration and generated forecast worksheets
- Regenerable forecasts as your circumstances change

## Download

**[Download the latest CashCast release](https://github.com/mjnbrn/CashCast/releases/latest)**

CashCast requires **Microsoft Excel with VBA macro support**.

> [!IMPORTANT]
> CashCast contains VBA macros. Excel or Windows may block macros in files downloaded from the Internet. Only enable macros after confirming that you trust the source of the workbook.

## Getting Started

1. Open `CashCast.xlsm` in Microsoft Excel.
2. Enable macros if you trust the downloaded workbook.
3. Configure recurring income on **Income Setup**.
4. Configure recurring expenses on **Obligations**.
5. Select **Create Annual Budget**.
6. Enter the requested starting balance and forecast information.
7. Review the generated yearly forecast.

Do not save CashCast as `.xlsx`; doing so removes the VBA project required for forecast generation.

## What a Forecast Looks Like

CashCast generates calendar-year worksheets such as `2026`, `2027`, and `2028`.

Each forecast applies scheduled income and obligations to actual calendar dates and calculates the resulting projected balance over time.

![CashCast annual forecast with synthetic data](images/forecast.png)

*Generated CashCast annual forecast using synthetic data.*

The most useful number isn't necessarily your annual surplus. It's often the **lowest projected balance between now and your next paycheck**.

## How CashCast Thinks About Money

CashCast intentionally distinguishes between **planning averages** and **calendar forecasts**.

Normalized monthly and annual figures help answer:

> **"Does my budget work overall?"**

Generated forecasts help answer:

> **"Will the money be there when I need it?"**

Those figures may legitimately differ because forecasts use actual calendar occurrences. For example, a weekly expense can occur five times in some months even though its normalized monthly amount is based on an average.

## Documentation

Want the nitty-gritty?

**[Read the CashCast Technical Guide](docs/TECHNICAL_GUIDE.md)** for:

- Frequency and scheduling behavior
- Forecast-generation rules
- Partial-year forecasts
- Normalized vs. calendar calculations
- Workbook structure
- Validation and reconciliation behavior
- Troubleshooting
- Macro security
- Design assumptions and limitations

A portable **`CashCast_README.pdf`** is also included with the project.

The VBA source is available in **[`src/Module1.bas`](src/Module1.bas)** for inspection.

## Feedback and Issues

Found a bug, something confusing, or have an idea for CashCast? Please **[open a GitHub issue](https://github.com/mjnbrn/CashCast/issues)**.

Bug reports and feedback are welcome. CashCast is provided without a commitment to ongoing support or maintenance, but useful reports may help improve future releases.

## Disclaimer

CashCast is a personal budgeting and cash-flow forecasting tool provided for informational and educational purposes only.

**Think of CashCast as theorycrafting for your cash flow—not a substitute for your bank balance or professional financial advice.**

CashCast does not provide financial, investment, accounting, tax, or legal advice. Its forecasts are hypothetical projections based on the information entered into the workbook and its scheduling assumptions. They are not guarantees of future balances, transaction timing, available funds, or financial outcomes.

Do not rely on a CashCast forecast as a substitute for checking your actual bank balance, payment obligations, or other financial records before making financial decisions.

CashCast is provided **"AS IS"**, without warranty of any kind and without any commitment to support, maintain, update, correct, or continue development of the software.

CashCast is released under the **MIT License**. See [`LICENSE`](LICENSE) for the full license terms.

## Development Note

CashCast was developed with assistance from AI tools for coding, debugging, testing, and documentation. The project's design decisions and released functionality were reviewed and tested by the maintainer.

**Maintainer Note:** I still don't think AI should be used to generate images of Will Smith eating spaghetti, but I can appreciate the niche use cases. Can we get back to AI curing cancer?
