# Calculate and check figures · XLSX

Where does the reported 14.9% quarterly sales growth come from? Follow the figure back to its source cells, then calculate it a second way. You can start without knowing any formulas.

> [!WARNING]
> **Back up the original file and related data before you start.** Compatibility testing between Mokrew’s XLSX engine and other software is still incomplete. To prevent data loss, practice on a copy and check it in the original application.

## Find a row, column and cell

Download [Retail Sales.xlsx](../../assets/examples/en/retail-sales-performance.xlsx), open a copy and click **Edit** at the lower right. Check that **Sales analysis** is selected at the bottom.

Letters across the top mark columns. Numbers down the left mark rows. Column F meets row 12 at cell `F12`. Click it and look at the address box at the upper left. You can also type `F12` in that box and press Enter to jump there.

## Read the formula behind a value

The cell shows 540. Beside `fx`, the formula bar shows `=SUM(C12:E12)`. This adds the three sales channels from column C through column E in row 12. April’s 253, 178 and 109 add up to 540.

![F12 shows 540 and the formula bar shows the sum of C12 through E12](../../assets/screenshots/en/guide-xlsx.png)

**Click once to inspect a cell.** Typing with the cell selected replaces its contents. Press Esc to cancel before confirming, or **Undo** if you already confirmed.

## Trace the quarterly growth rate

Enter each address below in the address box and press Enter. Compare the formula bar with the result in the sheet.

| Cell | What it calculates | Result |
| --- | --- | --- |
| `F19` | July through September, `=SUM(F15:F17)` | Q3 sales of 2,000 |
| `F20` | April through June, `=SUM(F12:F14)` | Q2 sales of 1,740 |
| `K7` | This quarter divided by the previous one, minus one, `=F19/F20-1` | About 14.9% growth |

The difference is 260. Divide the increase of 260 by the previous quarter’s 1,740 to get about 0.1494. Displayed as a percentage with one decimal place, that is 14.9%.

## Enter a formula yourself

1. Use the address box to go to `F30` in the practice copy. Check that it is empty. If it contains data, pick another blank cell.
2. Click the empty cell once, type `=(F19-F20)/F20` and press Enter. Select the cell again. The formula bar should show your formula starting with an equals sign.
3. On **Home**, find the number formatting controls, under **Numbers and styles** in a narrow window. Click **Percent style**. If you see **15%**, click **Increase decimal** once. The cell now shows **14.9%**, matching the growth rate at the top.

The bottom bar may still show 0.149425… as the underlying value. The percentage format already handles the conversion. If the previous quarter has zero sales or missing data, check how growth should be reported before using this formula.

![F30 shows 14.9% from the difference between quarters divided by Q2, matching the growth figure above](../../assets/screenshots/en/guide-sum.png)

**Why does row 30 follow row 11?** The title and column headings are frozen, so the lower rows can scroll independently. Scroll up or enter `F12` in the address box and press Enter to return to the monthly figures.

## Ask an agent to double-check

Reference the workbook with `@` and choose **Read only**. Give the sheet name as well as the cell address so the agent checks the right sheet.

> Check K7 on “Sales analysis”. List the months in each quarter, the original totals and the calculation. Then check the growth rates by channel below the totals. Report any discrepancies and leave the formulas unchanged.

![Compare the quarterly totals in the reply with the formula in K7 on the sales sheet](../../assets/screenshots/en/excel.png)

## Check the chart and save a copy

Find **Net sales and cost** on the right. Its horizontal axis runs from April to September. The two lines correspond to net sales in column F and cost in column G. Check September first. Sales are 723 and cost is 381. After adding a month, check that the chart includes it.

Undo your extra calculation or keep a separate practice version. After saving, reopen the workbook and confirm the formulas, sheets and chart values are intact. See [Save, verify and recover files](saving.md).
