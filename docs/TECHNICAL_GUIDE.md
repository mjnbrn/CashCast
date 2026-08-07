# TheoryCashing Technical Guide

This document describes TheoryCashing's scheduling model, forecast behavior, workbook structure, validation rules, assumptions, and troubleshooting in greater detail.

TheoryCashing was formerly known as **CashCast**. Compatibility-sensitive worksheet names, table names, and public VBA entry points intentionally retain their established identifiers unless otherwise documented.

For installation, screenshots, downloads, and a quick-start overview, see the main [`README.md`](../README.md).

---

# 1. Forecasting Model

TheoryCashing is primarily a **cash-flow forecasting tool**.

Traditional monthly budgets are useful for answering:

> "On average, do I make more than I spend?"

TheoryCashing adds a second question:

> **"When the bill is due, will the money actually be in the account?"**

To answer that question, TheoryCashing models income and obligations on individual calendar dates and calculates a projected running balance.

A forecast is therefore concerned not only with **how much** money enters or leaves the budget, but also **when** those events occur.

---

# 2. Workbook Structure

TheoryCashing separates configuration from generated forecasts.

## Budget Summary

The **Budget Summary** worksheet provides a high-level planning view of the configured budget.

It is useful for understanding normalized income, obligations, and the overall relationship between the two.

Think of it as answering:

> **"Does my budget work overall?"**

## Income Setup

The **Income Setup** worksheet defines recurring income sources and their scheduling behavior.

Separate rows should be used when income sources follow different schedules.

For example, two people who are both paid biweekly but receive their paychecks on alternating Fridays should have separate income entries.

## Obligations

The **Obligations** worksheet defines recurring expenses and their scheduling behavior.

Examples include rent or mortgage, utilities, insurance, loan payments, credit cards, subscriptions, phone and Internet, childcare, savings or regular transfers, and other predictable expenses.

The goal is to describe **when money is expected to leave available cash**, rather than merely its average monthly cost.

## Forecast Worksheets

Generated forecast worksheets are named for their calendar year, such as `2026`, `2027`, and `2028`.

Each generated worksheet is headed **THEORYCASHING — YYYY FORECAST** and represents projected cash flow on actual calendar dates.

---

# 3. Supported Frequencies

TheoryCashing currently uses different supported frequency sets for income and obligations.

## Income Frequencies

Income Setup supports:

- **Weekly**
- **Biweekly**
- **Semimonthly**
- **Monthly**

## Obligation Frequencies

Obligations supports:

- **Monthly**
- **Weekly**
- **Four Times Monthly**
- **Bi-weekly**
- **Quarterly**
- **Annual (Jan)** through **Annual (Dec)**

The labels **Biweekly** and **Bi-weekly** currently appear differently in the two configuration areas but both describe a recurring 14-day schedule.

---

# 4. Frequency Behavior

## Weekly

Weekly transactions follow the calendar. A weekly transaction occurs approximately 52 times per year and can occur five times during some calendar months.

For this reason, a weekly transaction should not be treated as simply "four times per month."

## Four Times Monthly

**Four Times Monthly** is an obligation frequency. Use it when an obligation should occur exactly four times during each month.

This is intentionally different from **Weekly**. A weekly obligation follows the calendar and can occur five times during some months. A Four Times Monthly obligation is limited to four occurrences within each month.

## Biweekly / Bi-weekly

Biweekly schedules recur every 14 days and are anchored to a known **Biweekly Anchor Date**.

Income currently uses the label **Biweekly**, while Obligations uses **Bi-weekly**. The scheduling concept is the same.

## Semimonthly

Semimonthly income represents two scheduled occurrences within a calendar month rather than a 14-day recurrence.

This distinction matters because **semimonthly and biweekly are not equivalent**. Biweekly schedules normally produce approximately 26 occurrences per year, while semimonthly schedules normally produce 24.

## Monthly

Monthly transactions are scheduled according to their configured monthly timing.

## Quarterly

Quarterly obligations occur according to their configured quarterly schedule.

## Annual

Annual obligations use month-specific frequency options from `Annual (Jan)` through `Annual (Dec)`, allowing an annual expense to be placed into its expected calendar month.

---

# 5. Normalized Amounts vs. Forecast Amounts

TheoryCashing intentionally uses two related but different concepts.

## Normalized Figures

Normalized monthly and annual figures are **planning averages**. They make it easier to compare income and expenses on a common monthly or annual basis.

For example, a weekly expense can be converted into a normalized monthly amount even though the actual number of weekly occurrences varies between individual months.

Normalized figures are useful for answering:

> **"Does my budget work overall?"**

## Forecast Figures

Forecast figures are generated from **actual scheduled calendar occurrences**.

If a weekly payment occurs five times during a particular month, all five occurrences are represented in the forecast.

Forecast figures are useful for answering:

> **"Will the money be there when I need it?"**

Because the two calculations serve different purposes:

> **Normalized monthly figures are planning averages; forecast totals use actual calendar occurrences.**

Small differences between normalized annual figures and calendar-year forecast totals can therefore be legitimate.

---

# 6. Generating a Forecast

Once Income Setup and Obligations are configured, select **Create Annual Budget**.

TheoryCashing validates the configuration and collects the information needed to generate the forecast, including the starting bank balance and applicable forecast information.

After the required information has been collected and validated, TheoryCashing creates or updates the applicable forecast worksheet and opens the completed forecast.

---

# 7. Starting Balance

The starting balance should represent the amount of money actually available at the beginning of the forecast.

TheoryCashing then projects that balance forward using scheduled income and obligations.

A forecast should not be treated as an accounting ledger or substitute for bank transaction history. For an updated projection, it is generally preferable to begin with a recent known bank balance and regenerate the forecast.

---

# 8. Partial-Year Forecasts

TheoryCashing does not require a forecast to begin on January 1.

For example, if an actual bank balance is known on August 6, that balance can be used as the starting point for the remainder of that year's forecast.

Transactions occurring before the starting point are not retroactively applied to that balance. This behavior is intentional.

TheoryCashing interprets the known bank balance as representing financial activity that has already occurred through the starting point. The forecast is therefore **forward-looking**.

This allows TheoryCashing to be useful without requiring the user to reconstruct every transaction that occurred earlier in the year.

---

# 9. Future-Year Forecasts

TheoryCashing can generate forecasts for subsequent calendar years after the current forecast configuration has been established.

Generated worksheets remain separated by year. This provides a convenient way to examine how recurring schedules fall across future calendars while retaining yearly forecast boundaries.

As with all forecasts, future-year projections depend entirely on the assumption that the configured income, obligations, amounts, and schedules remain valid.

---

# 10. Daily Forecast Behavior

TheoryCashing applies scheduled transactions to individual dates.

Depending on activity on a particular date, a forecast can include income received, obligations paid, net daily change, and projected running balance.

When multiple transactions occur on the same date, TheoryCashing consolidates them into that day's forecast calculations.

The projected balance therefore reflects the cumulative effect of scheduled activity over time.

---

# 11. Reading the Forecast

The most important forecast number is not necessarily the annual surplus.

A household can have positive annual cash flow and still experience a short-term cash shortage when several obligations occur before the next income deposit.

When reviewing a forecast, pay particular attention to:

- Low projected balances
- The minimum projected balance
- Dates immediately before major income deposits
- Clusters of obligations
- Large periodic expenses
- Months containing additional weekly occurrences
- Differences between normalized figures and actual calendar totals

TheoryCashing is intended to make these timing problems visible before they occur.

---

# 12. Updating a Forecast

Income and obligations change over time.

When circumstances materially change:

1. Update the applicable entries in **Income Setup** or **Obligations**.
2. Confirm that amounts and timing remain accurate.
3. Obtain a recent actual bank balance when possible.
4. Generate a new forecast.
5. Review upcoming low-balance periods.

TheoryCashing is best treated as a **rolling view of future liquidity**, rather than a static annual budget.

---

# 13. Validation and Reconciliation

TheoryCashing performs validation intended to detect configuration or calculation problems before or during forecast generation.

Validation is intended to prevent obviously invalid configuration data from silently producing misleading forecasts.

TheoryCashing also includes reconciliation checks intended to identify inconsistencies between expected forecast behavior and generated results.

These safeguards improve reliability but do not guarantee that a forecast accurately represents the user's real-world financial circumstances. A configuration can be mathematically valid while still describing the wrong schedule.

---

# 14. Invalid Balance Protection

TheoryCashing includes safeguards intended to detect invalid balance calculations.

If a generated forecast displays:

> **Forecast contains an invalid balance value**

do not rely on that forecast until the underlying problem has been investigated.

The message indicates that TheoryCashing encountered a balance value that it does not consider valid for continued forecast calculations.

---

# 15. Calendar and Posting-Date Considerations

TheoryCashing forecasts scheduled financial activity. Actual bank posting behavior can differ because of weekends, bank holidays, employer payroll processing, merchant processing, automatic-payment timing, delayed or early deposits, transaction holds, unexpected expenses, and variable bills.

A scheduled transaction date should therefore not be interpreted as a guarantee that a bank will post the transaction on precisely that date.

This is particularly important when a projected balance is close to zero.

---

# 16. Troubleshooting

## Forecast Buttons Do Not Work

Confirm that:

- The workbook is saved as `.xlsm`.
- Macros are enabled.
- Excel has not blocked the downloaded file.
- The VBA project is still present.

Saving TheoryCashing as `.xlsx` removes the VBA project required for forecast generation.

## Windows Says Macros Are Blocked

Windows may mark a workbook downloaded from the Internet as originating from an untrusted location.

If you trust the copy of TheoryCashing you downloaded:

1. Close TheoryCashing and Excel.
2. In File Explorer, right-click `TheoryCashing.xlsm`.
3. Select **Properties**.
4. On the **General** tab, select **Unblock** if that option is present.
5. Select **Apply** and then **OK**.
6. Reopen `TheoryCashing.xlsm`.

Only unblock and enable macros in a copy you trust.

## A Forecast Looks Incorrect

Review the corresponding Income Setup and Obligations entries, particularly amount, frequency, timing, start or applicable dates, anchor dates, and special scheduling options.

A timing configuration error can produce a forecast that is mathematically correct but does not represent the intended real-world schedule.

## Forecast and Normalized Annual Figures Differ

This is not necessarily an error.

Normalized figures are planning averages. Forecast figures are generated from actual calendar occurrences.

Weekly and other calendar-dependent schedules can therefore legitimately produce differences.

---

# 17. Macro Security

TheoryCashing contains VBA code and should be treated like other executable software.

When obtaining TheoryCashing:

- Download it from a source you trust.
- Scan the file using appropriate security software.
- Review the VBA source if desired.
- Do not enable macros in an untrusted copy.

The VBA source distributed with the project is available in [`src/Module1.bas`](../src/Module1.bas). This allows the macro code to be inspected without first enabling it inside Excel.

If you modify the VBA code and redistribute TheoryCashing, clearly disclose that the macros have been modified.

---

# 18. Backups

Before making significant changes to TheoryCashing or its VBA code, save a backup copy.

Keeping a known-good workbook after successfully testing forecast generation is also recommended.

Generated forecasts can be recreated, but configuration mistakes or VBA modifications can alter workbook behavior.

---

# 19. Limitations

TheoryCashing is designed primarily for **cash-flow forecasting**.

It is not intended to provide:

- Bank reconciliation
- Tax preparation
- Formal accounting
- Investment advice
- Credit reporting
- Automated bank synchronization
- Guaranteed future balances

TheoryCashing does not know about a transaction unless the workbook configuration causes that transaction to appear in the forecast.

Unexpected financial activity will not magically appear in a projection.

---

# 20. Design Assumptions

TheoryCashing assumes that:

- Configured amounts reasonably represent expected transactions.
- Configured schedules reasonably represent when those transactions will occur.
- The starting bank balance is accurate.
- Recurring schedules remain applicable for the forecast period unless the configuration is changed.
- Forecasts are estimates rather than guarantees.

The quality of a forecast is therefore directly related to the quality of its inputs.

---

# 21. Recommended Workflow

A practical ongoing workflow is:

1. Maintain recurring income in **Income Setup**.
2. Maintain recurring expenses in **Obligations**.
3. Periodically obtain an actual current bank balance.
4. Generate a fresh forecast from that balance.
5. Review upcoming low-balance dates.
6. Adjust spending, transfers, or payment timing when appropriate.
7. Regenerate the forecast whenever the financial situation materially changes.

This approach treats TheoryCashing as a continuously refreshable forecast rather than a static plan created once per year.

---

# 22. Source Code

TheoryCashing's VBA source is maintained in [`src/Module1.bas`](../src/Module1.bas).

The source file exists both for transparency and to make VBA changes reviewable through normal Git version-control workflows.

The `.xlsm` workbook remains the executable distribution of TheoryCashing.

---

# 23. Disclaimer

TheoryCashing is a personal budgeting and cash-flow forecasting tool provided for informational and educational purposes only.

**Think of TheoryCashing as theorycrafting for your cash flow—not a substitute for your bank balance or professional financial advice.**

TheoryCashing does not provide financial, investment, accounting, tax, or legal advice.

Forecasts produced by TheoryCashing are hypothetical projections based entirely on the information entered into the workbook and its scheduling assumptions. They are not guarantees of future balances, available funds, transaction timing, or financial outcomes.

Do not rely on a TheoryCashing forecast as a substitute for checking your actual bank balance, payment obligations, or other financial records before making financial decisions.

TheoryCashing is provided **"AS IS"**, without warranty of any kind. You are solely responsible for how you configure, modify, interpret, and use the workbook and for any decisions made using its output.

TheoryCashing is provided without any commitment to support, maintain, update, correct, or continue development of the software.

TheoryCashing is released under the **MIT License**. See [`LICENSE`](../LICENSE) for the full license terms.
