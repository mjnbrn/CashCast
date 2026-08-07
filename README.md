# CashCast

**CashCast** is a macro-enabled Excel workbook for forecasting personal or household cash flow.

Instead of treating a budget as a collection of monthly averages, CashCast builds a **day-by-day cash-flow forecast** from your actual income schedule, recurring obligations, and current bank balance.

The goal is simple:

> **See when money actually comes in, when money actually goes out, and what your projected bank balance will be on any day in the future.**

---
![CashCast Budget Summary with synthetic data](images/budget-summary.png)

*CashCast Budget Summary using synthetic data.*

## Features

- Day-by-day cash-flow forecasting
- Supports multiple income sources
- Supports recurring and scheduled obligations
- Generates separate forecast worksheets by year
- Uses an actual bank balance as the starting point for a forecast
- Supports forecasts beginning partway through a year
- Carries forecasting naturally across calendar years
- Consolidates multiple transactions occurring on the same date
- Provides normalized monthly and annual planning figures
- Tracks projected running balances
- Identifies low-balance periods
- Includes validation and reconciliation checks
- Keeps configuration separate from generated forecast sheets
- Forecasts can be regenerated as circumstances change

---

## Requirements

CashCast requires:

- Microsoft Excel
- A version of Excel that supports VBA macros
- Macros enabled for the workbook

The workbook is distributed as **`CashCast.xlsm`** because its forecast-generation features use VBA.

> [!IMPORTANT]
> Excel may block macros in files downloaded from the Internet or received from another person. Only enable macros after confirming that you trust the source of the workbook.


## Download

**[Download CashCast v1.0.0](https://github.com/mjnbrn/CashCast/releases/latest)**

Requires Microsoft Excel with VBA macro support.


---

# Getting Started

## 1. Open the workbook

Open `CashCast.xlsm` in Microsoft Excel.

If Excel displays a security warning, review it and enable the workbook's macros if you trust the file.

Do not save the workbook as `.xlsx`. Doing so will remove the VBA project required to generate forecasts.

---

## 2. Configure Income

Open the **Income Setup** worksheet.

Enter each recurring source of income and configure its amount, frequency, and timing.

CashCast uses this information to determine the dates on which income should appear in a forecast.

Use separate rows when income sources have different schedules.

For example, two people who are both paid biweekly but receive their paychecks on different Fridays should have separate income entries.

---

## 3. Configure Obligations

Open the **Obligations** worksheet.

Enter recurring expenses such as:

- Rent or mortgage
- Utilities
- Insurance
- Loan payments
- Credit cards
- Subscriptions
- Phone and Internet
- Childcare
- Regular transfers or savings
- Other predictable expenses

Configure each obligation using the appropriate frequency and timing options.

The objective is to describe **when the money will actually leave your available cash**, not merely its average monthly cost.

### Four Times Monthly obligations

Use **Four Times Monthly** when an obligation occurs exactly four times during each month.

This is different from **Weekly**. A weekly obligation follows the calendar and can occur five times in some months. A Four Times Monthly obligation is intentionally limited to four occurrences in the month.

---

# Understanding Frequencies

CashCast uses different supported frequency sets for income and obligations. Choose the option that best represents how the transaction actually occurs.

## Income frequencies

Income Setup supports:

- **Weekly**
- **Biweekly**
- **Semimonthly**
- **Monthly**

## Obligation frequencies

Obligations supports:

- **Monthly**
- **Weekly**
- **Four Times Monthly**
- **Bi-weekly**
- **Quarterly**
- **Annual (Jan)** through **Annual (Dec)**

### Weekly

Use when a transaction occurs every week.

Because calendar years contain approximately 52 weeks, weekly transactions should not be treated as simply "four times per month."

### Biweekly / Bi-weekly

Income uses the label **Biweekly**. Obligations uses **Bi-weekly** in the current dropdown. Both describe a 14-day recurring schedule anchored by a known **Biweekly Anchor Date**.

When possible, describe the real-world schedule rather than manually converting everything into a monthly amount.

---

# Normalized Amounts vs. Forecast Amounts

CashCast intentionally uses two related but different concepts.

## Normalized figures

Normalized monthly and annual figures are **planning averages**.

They make it easier to understand the overall relationship between income and expenses.

For example, a weekly expense can be expressed as an average monthly amount even though the actual number of occurrences varies from month to month.

## Forecast figures

Forecast totals are based on **actual calendar occurrences**.

If a weekly payment occurs five times during a particular month, all five payments appear in the forecast.

Because of this:

> **Normalized monthly figures are planning averages; forecast totals use actual calendar occurrences.**

Small differences between normalized figures and calendar-year forecast totals can therefore be completely legitimate.

---

# Generating a Forecast

Once Income Setup and Obligations are configured, use CashCast's forecast controls to generate a forecast. Select **Create Annual Budget** and follow the prompts; CashCast validates the setup, collects the required forecast information, and then opens the completed annual forecast.

You will be asked for information including the starting bank balance and applicable forecast date.

The starting balance should represent the amount of money actually available at the beginning of the forecast.

CashCast then projects the balance forward using the configured income and obligations.

---

## Starting Partway Through a Year

You do not need to begin a forecast on January 1.

For example, if you know your actual bank balance on August 6, you can use that balance as the starting point and generate the remainder of that year's forecast.

Transactions before the starting point are not retroactively applied to the starting balance.

This makes CashCast useful as a **forward-looking cash-flow tool**, rather than requiring you to reconstruct every transaction that occurred earlier in the year.

---

# Forecast Worksheets

Generated forecast worksheets are named for their calendar year, such as:

- `2026`
- `2027`
- `2028`

Each generated forecast is headed **CASHCAST — YYYY FORECAST**.

![CashCast annual forecast with synthetic data](images/forecast.png)

*Generated CashCast annual forecast using synthetic data.*

Each forecast provides a daily view of projected cash flow.

Depending on activity on a particular date, the forecast can show:

- Income received
- Obligations paid
- Net daily change
- Projected running balance

When multiple transactions occur on the same date, CashCast consolidates them into that day's forecast calculations.

---

# Reading the Forecast

The most important number is not necessarily your annual surplus.

It is your **projected balance over time**.

A household can have positive annual cash flow and still encounter a short-term cash shortage if several obligations occur before the next paycheck.

CashCast is designed to make those timing problems visible.

Pay particular attention to:

- Low projected balances
- Dates immediately before major income deposits
- Clusters of obligations
- Large periodic expenses
- Differences between normalized planning totals and calendar forecast totals

---

# Budget Summary

The **Budget Summary** worksheet provides a higher-level view of the configured budget.

It is intended for planning and orientation, while the generated yearly worksheets provide the detailed calendar forecast.

The summary and forecast complement each other:

**Budget Summary -> "Does my budget work overall?"**

**Forecast -> "Will the money be there when I need it?"**

---

# Updating Your Budget

Income and expenses change.

When they do:

1. Update the appropriate entries in **Income Setup** or **Obligations**.
2. Confirm that the timing information is still correct.
3. Generate a new forecast.

It is generally better to regenerate a forecast from a recent known bank balance than to treat an old projection as if it were an accounting ledger.

CashCast is a forecasting tool, not a replacement for your bank's transaction history or accounting software.

---

# Important Notes

## Forecasts are estimates

A forecast is only as accurate as the information entered into CashCast.

Unexpected expenses, variable bills, missed income, transaction timing, bank processing, holidays, and other real-world events can cause actual balances to differ from projections.

## Bank posting dates may differ

The date on which a bank posts a transaction may not always match its scheduled date.

Keep this in mind when projected balances are close to zero.

## Invalid balance protection

CashCast includes safeguards intended to detect invalid balance calculations.

If a generated forecast displays:

**Forecast contains an invalid balance value**

do not rely on that forecast until the underlying problem has been investigated.

---

# Recommended Workflow

A practical way to use CashCast is:

1. Maintain your recurring income in **Income Setup**.
2. Maintain recurring expenses in **Obligations**.
3. Periodically obtain your actual current bank balance.
4. Generate a fresh forecast from that balance.
5. Review upcoming low-balance dates.
6. Adjust spending, transfers, or payment timing when appropriate.
7. Regenerate the forecast whenever your financial situation materially changes.

This turns CashCast into a rolling view of future liquidity rather than a static monthly budget.

---

# Sharing and Macro Security

CashCast contains VBA code.

If you receive a copy from someone else, you should treat it like any other executable file:

- Obtain it from a source you trust.
- Scan the file using appropriate security software.
- Review the VBA source if desired.
- Do not enable macros in an untrusted copy.

If you modify the VBA code and redistribute CashCast, clearly disclose that the macros have been modified.

---

# Backups

Before making significant changes to CashCast or its VBA code, save a backup copy.

It is also a good idea to keep a known-good version after successfully testing forecast generation.

---

# Limitations

CashCast is designed primarily for **cash-flow forecasting**.

It is not intended to provide:

- Bank reconciliation
- Tax preparation
- Formal accounting
- Investment advice
- Credit reporting
- Automated bank synchronization
- Guaranteed future balances

CashCast does not know about a transaction unless its configuration causes that transaction to appear in the forecast.

---

# Troubleshooting

### Forecast buttons do not work

Confirm that:

- The workbook is saved as `.xlsm`.
- Macros are enabled.
- Excel has not blocked the downloaded file.
- The VBA project is still present.

### Windows says macros are blocked

Windows may mark a workbook downloaded from the Internet as coming from an untrusted location. If you trust the copy of CashCast you downloaded:

1. Close CashCast and Excel.
2. In File Explorer, right-click `CashCast.xlsm` and select **Properties**.
3. On the **General** tab, check **Unblock** if that option is present.
4. Select **Apply**, then **OK**.
5. Reopen `CashCast.xlsm` in Excel.

Only unblock and enable macros in a copy you trust.

### A forecast looks incorrect

Check the corresponding entries in **Income Setup** and **Obligations**, especially:

- Amount
- Frequency
- Timing
- Start or applicable dates
- Any special scheduling options

A timing configuration error can produce a forecast that is mathematically correct but does not represent the intended real-world schedule.

### The forecast and normalized annual figures differ

This is not necessarily an error.

Normalized figures are planning averages. Forecast figures are generated from actual occurrences on the calendar.

Weekly, periodic, and other calendar-dependent transactions can therefore produce differences.

---

# Design Philosophy

Traditional monthly budgets answer:

> "On average, do I make more than I spend?"

CashCast tries to answer a second question:

> **"When the bill is due, will the money actually be in the account?"**

That distinction is the reason CashCast models individual calendar dates rather than relying exclusively on monthly averages.

---

## Disclaimer

CashCast is a personal budgeting and cash-flow forecasting tool provided for informational and educational purposes only.

**Think of CashCast as theorycrafting for your cash flow—not a substitute for your bank balance or professional financial advice.**

CashCast does not provide financial, investment, accounting, tax, or legal advice. Forecasts produced by CashCast are hypothetical projections based entirely on the information entered into the workbook and its scheduling assumptions. They are not guarantees of future balances, available funds, transaction timing, or financial outcomes.

Do not rely on a CashCast forecast as a substitute for checking your actual bank balance, payment obligations, or other financial records before making financial decisions.

CashCast is provided **"AS IS"**, without warranty of any kind. You are solely responsible for how you configure, modify, interpret, and use the workbook and for any decisions made using its output.

CashCast is provided without any commitment to support, maintain, update, correct, or continue development of the software.

CashCast is released under the **MIT License**. See the `LICENSE` file for the full license terms.

---

## Feedback and Issues

Found a bug, something confusing, or have an idea for CashCast? Please open an issue on GitHub.

Bug reports and feedback are welcome. CashCast is provided without a commitment to ongoing support or maintenance, but useful reports may help improve future releases.

---

## Development Note

CashCast was developed with assistance from AI tools for coding, debugging, testing, and documentation. The project’s design decisions and released functionality were reviewed and tested by the maintainer.

**Maintainer Note:** I still don't think AI should be used to generate images of Will Smith eating spaghetti, but I can appreciate the niche use cases. Can we get back to AI curing cancer?
