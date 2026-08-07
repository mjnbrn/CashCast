# TheoryCashing User Guide

TheoryCashing is a macro-enabled Microsoft Excel workbook that creates day-by-day personal or household cash-flow forecasts. It helps answer a practical question:

> **When the bill is due, will the money actually be in the account?**

TheoryCashing was formerly known as **CashCast**. The product name changed; the core forecasting model and compatibility-sensitive workbook identifiers remain intact.

## Before You Begin

TheoryCashing requires desktop Microsoft Excel with VBA macro support. It is not designed for Excel for the web, Google Sheets, or spreadsheet applications that cannot run Excel VBA.

The workbook contains executable VBA macros. Download it only from a source you trust, scan it using appropriate security software, and review the source in [`src/Module1.bas`](../src/Module1.bas) if desired.

Do not save the workbook as `.xlsx`. That format removes the VBA project required for forecast generation.

## Open TheoryCashing

1. Download `TheoryCashing.xlsm` from the latest release.
2. Close Microsoft Excel before changing downloaded-file security properties.
3. In File Explorer, right-click `TheoryCashing.xlsm` and select **Properties**.
4. If **Unblock** appears on the General tab, select it, then choose **Apply** and **OK**.
5. Open `TheoryCashing.xlsm` in desktop Microsoft Excel.
6. Enable macros only if you trust the file and its source.

If the workbook buttons are missing, open Excel's Macro dialog with **Alt+F8**, run `ReinstallAllButtons`, and return to the workbook.

## Workbook Overview

TheoryCashing separates reusable configuration from generated forecasts.

### Budget Summary

The **Budget Summary** sheet compares normalized monthly income and obligations. It shows the projected monthly surplus or shortfall and provides embedded operating guidance.

Normalized figures are planning averages. They are useful for determining whether the budget works overall, but they do not describe the exact timing of cash movements.

### Income Setup

The **Income Setup** sheet defines recurring income sources. Each active row can describe:

- Person and employer
- Display label
- Frequency
- Timing method and payday rules
- Amount received per occurrence
- A biweekly anchor date when applicable
- Normalized projected monthly income

Use **Add Income Source** to append another configured row.

### Obligations

The **Obligations** sheet defines recurring bills, spending budgets, subscriptions, savings contributions, transfers, and other predictable outgoing cash. Each active row can describe:

- Obligation and category
- Frequency
- Amount paid per occurrence
- Typical weekday or calendar day
- Biweekly anchor date when applicable
- Quarterly start month when applicable
- Normalized monthly cost

Use **Add Obligation** to append another configured row.

### Annual Forecasts

Generated forecast sheets are named for the applicable year, such as `2026` or `2027`. Each row represents one calendar date and shows:

- Income expected that day
- Amount in
- Planned expenses expected that day
- Amount out
- Projected running balance
- Weekday
- Optional reconciliation marker

The headline area reports the starting balance, ending balance, normalized annual surplus, forecast-period change, variance from normalized planning, and the lowest projected balance after the latest reconciliation marker.

## Configure Income

1. Open **Income Setup**.
2. Enter an identifying person, employer, or display label.
3. Select the frequency that matches how the money is actually received.
4. Configure the timing method and applicable payday rule.
5. Enter the amount received on each occurrence.
6. For biweekly income, enter any known valid payday as the anchor date.
7. Review the calculated projected monthly amount.

Supported income frequencies are Weekly, Biweekly, Semimonthly, and Monthly.

Blank identity fields disable an income row.

## Configure Obligations

1. Open **Obligations**.
2. Enter a clear obligation name and category.
3. Select the frequency that matches when the payment actually occurs.
4. Enter the amount paid on each occurrence.
5. Configure the applicable weekday, calendar day, anchor date, or start month.
6. Review the calculated monthly cost.

Supported obligation frequencies include Monthly, Weekly, Four Times Monthly, Bi-weekly, Quarterly, and month-specific Annual schedules.

**Weekly** and **Four Times Monthly** are intentionally different. Weekly follows the calendar and can occur five times in some months. Four Times Monthly uses only the first four matching weekdays in each month.

## Create an Annual Forecast

1. Review **Income Setup** and **Obligations** for completeness.
2. Open **Budget Summary**.
3. Select **Create Annual Budget**.
4. Enter the four-digit forecast year.
5. If a forecast for that year already exists, choose whether to replace it, create another version, or cancel.
6. Select an available prior-year forecast or enter a manual starting balance.
7. For a current-year forecast, optionally enter a recent end-of-day reconciliation date and cleared balance.
8. Review the generated forecast sheet.

Future-year forecasts can use the ending balance from a prior-year forecast as their starting balance.

## Reconcile to Reality

A forecast is forward-looking and is not a bank ledger. When actual circumstances diverge from the projection:

1. Update changed income or obligations.
2. Obtain a recent actual cleared bank balance.
3. Generate a current-year forecast from that checkpoint date and balance.
4. Review projected activity after the checkpoint.

Transactions before a custom checkpoint are not retroactively applied. The checkpoint represents the known end-of-day balance after earlier activity has already occurred.

## Read the Forecast

Pay particular attention to:

- The lowest projected running balance
- The date on which that low occurs
- Balances immediately before paydays
- Clusters of bills and periodic expenses
- Months with additional weekly occurrences
- Differences between normalized and calendar totals

A positive annual surplus does not guarantee that the account remains positive every day. TheoryCashing is designed to expose those timing gaps.

Normalized monthly and annual values are planning averages. Forecast totals use actual calendar occurrences, so legitimate differences can occur.

## Troubleshooting

### Buttons are missing

Run `ReinstallAllButtons` from Excel's Macro dialog using **Alt+F8**.

### Buttons do not run

Confirm that the workbook is still saved as `.xlsm`, macros are enabled, and the downloaded file is not blocked by Windows.

### A forecast looks wrong

Check each source row's amount, frequency, timing method, payday rule, anchor date, typical day, and quarterly start month. A mathematically valid schedule can still describe the wrong real-world timing.

### Totals differ from Budget Summary

This is not necessarily an error. Budget Summary uses normalized planning averages; generated forecasts use actual calendar occurrences.

### The forecast reports an invalid balance value

Do not rely on that forecast until the cause is corrected. Review edited forecast inputs and configuration values, then regenerate the forecast.

## Security and Limitations

TheoryCashing:

- Does not replace your bank balance or financial records
- Does not automatically import bank transactions
- Does not account for unexpected activity unless you configure it
- Does not guarantee transaction posting dates or future balances
- Does not provide financial, investment, accounting, tax, or legal advice

Actual posting behavior may differ because of weekends, holidays, payroll processing, merchant processing, transaction holds, early or delayed deposits, unexpected spending, and variable bills.

## Recommended Ongoing Workflow

1. Maintain recurring income and obligations.
2. Periodically obtain an actual cleared balance.
3. Generate a fresh forecast from that balance.
4. Review upcoming low-balance dates.
5. Adjust spending, transfers, or payment timing when appropriate.
6. Regenerate whenever circumstances materially change.

## Additional Documentation

For scheduling details, validation behavior, design assumptions, and implementation notes, see the [`TheoryCashing Technical Guide`](TECHNICAL_GUIDE.md).

TheoryCashing is released under the [MIT License](../LICENSE).

## Disclaimer

TheoryCashing is a personal budgeting and cash-flow forecasting tool provided for informational and educational purposes only.

Forecasts are hypothetical projections based entirely on the information entered into the workbook and its scheduling assumptions. They are not guarantees of future balances, available funds, transaction timing, or financial outcomes.

Do not rely on a TheoryCashing forecast as a substitute for checking your actual bank balance, payment obligations, or other financial records before making financial decisions.

TheoryCashing is provided **"AS IS"**, without warranty of any kind and without any commitment to support, maintain, update, correct, or continue development of the software.
