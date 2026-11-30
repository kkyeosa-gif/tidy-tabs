# Handoff 2026-11-30: templates built and tested (LibreOffice Calc 24.2.7.2 only)

Topics: tasks/team-topics-2026-11-30.md. Hooks: tasks/hooks-2026-11-30.md (its "to confirm" values are superseded by the confirmed values below and the posts). Test record: tasks/briefs.md "2026-11-30 템플릿 제작/검증". Nothing was opened in Excel or Google Sheets.

## Topic 1
# Handoff 01: tidy-tabs-invoiced-vs-collected.xlsx (topic 1)

All values below were recalculated in LibreOffice Calc 24.2.7.2 (headless) only. Nothing was opened in Excel or Google Sheets. Sample data is fictional (a freelance designer's clients). Function: `invoiced_vs_collected` (SCR/builders/01_invoiced_vs_collected.py).

## Tabs (in order): Months, Invoices, Payments, How to use

### Months
- A1 "First month", **B1 = 09/01/2026** (yellow input; any date in the first month), C1 note.
- A2 italic note. Header row 4: A Month end | B Invoiced | C Collected | D Open at month end | E Change in open. Data rows **5 to 16** (12 months).
- Summary G4:H4 header "Totals and checks / Value"; H5 First month (B1) OK; H6 Open before the first month; H7 Invoiced, sum of the 12 months; H8 Invoices dated in the 12 months (one SUMIFS); H9 Collected, sum of the 12 months; H10 Payments dated in the 12 months (one SUMIFS); H11 Open at the last month end, rebuilt (H6 + H7 - H9); H12 Invoices tab as-of date; H13 Open at that date, from this table; H14 Open at that date, Invoices tab (J8); H15 Invoices CHECK; **H16 CHECK**.

### Invoices
- A1 "As of", **B1 = 12/31/2026** (yellow; typed, no TODAY).
- Header row 4: A Invoice no. | B Client | C Invoice date | D Amount | E Paid by the as-of date | F Open at the as-of date | G Status. Rows **5 to 1004** (yellow A:D).
- Summary I4:J4 header; J5 As-of date (B1); J6 Invoiced through B1; J7 Paid through B1 (every payment row); **J8 Open at B1, by date (J6 - J7)**; J9 Sum of Open at the as-of date (F); J10 - Paid ahead on invoices dated after B1; J11 - Paid through B1, invoice no. not on this list; **J12 Difference (J8 - (J9 - J10 - J11))**; J13 Invoice rows showing Check; J14 Typed below row 1004; J15 Payments CHECK; **J16 CHECK**.
- Status values: Paid, Part paid, Unpaid, Not yet invoiced, Check: as-of date (B1), Check: no invoice no., Check: date blank or text, Check: amount blank or text, Check: invoice no. listed twice, Check: overpaid, Check: payments below zero.

### Payments
- A1, A2 italic notes. Header row 4: A Invoice no. | B Date paid | C Amount | D Flag | E Counted in month. Rows **5 to 2004** (yellow A:C).
- Summary G4:H4 header; H5 Payment rows; H6 Payments total; H7 Rows showing Check; H8 Paid before invoice date (rows); H9 Refund or credit (rows); H10 Typed below row 2004; **H11 CHECK**.
- Flag values: OK, Paid before invoice date, Refund or credit, Check: not on the invoice list, Check: no invoice no., Check: date blank or text, Check: amount blank or text.

## Exact formula text (row 5)
- Months A5: `=IF($H$5<>"OK","",EOMONTH($B$1,ROW()-5))`
- Months B5 (Invoiced): `=IF(A5="","",ROUND(SUMIFS(Invoices!$D$5:$D$1004,Invoices!$C$5:$C$1004,">="&EOMONTH(A5,-1)+1,Invoices!$C$5:$C$1004,"<"&A5+1),2))`
- Months C5 (Collected): `=IF(A5="","",ROUND(SUMIFS(Payments!$C$5:$C$2004,Payments!$B$5:$B$2004,">="&EOMONTH(A5,-1)+1,Payments!$B$5:$B$2004,"<"&A5+1),2))`
- Months D5 (Open at month end): `=IF(A5="","",ROUND(SUMIFS(Invoices!$D$5:$D$1004,Invoices!$C$5:$C$1004,"<"&A5+1)-SUMIFS(Payments!$C$5:$C$2004,Payments!$B$5:$B$2004,"<"&A5+1),2))`
- Months E5: `=IF(A5="","",ROUND(D5-$H$6,2))`; E6: `=IF(A6="","",ROUND(D6-D5,2))`
- Months H16: `=IF($H$5<>"OK","Check",IF(AND(ROUND(H7-H8,2)=0,ROUND(H9-H10,2)=0,ROUND(H11-D16,2)=0,OR(H13="Not one of the month ends",ROUND(N(H13)-N(H14),2)=0),H15="OK"),"OK","Check"))`
- Invoices E5 (Paid by the as-of date): `=IF(OR(TRIM(A5&"")="",$J$5<>"OK"),"",ROUND(SUMIFS(Payments!$C$5:$C$2004,Payments!$A$5:$A$2004,A5,Payments!$B$5:$B$2004,"<"&$B$1+1),2))`
- Invoices F5 (Open at the as-of date): `=IF(OR(E5="",NOT(ISNUMBER(C5)),NOT(ISNUMBER(D5))),"",IF(C5>=$B$1+1,"",ROUND(D5-E5,2)))`
- Invoices G5: `=IF(AND(TRIM(A5&"")="",TRIM(B5&"")="",C5="",D5=""),"",IF($J$5<>"OK","Check: as-of date (B1)",IF(TRIM(A5&"")="","Check: no invoice no.",IF(NOT(ISNUMBER(C5)),"Check: date blank or text",IF(NOT(ISNUMBER(D5)),"Check: amount blank or text",IF(SUMPRODUCT(--($A$5:$A$1004=A5))>1,"Check: invoice no. listed twice",IF(C5>=$B$1+1,"Not yet invoiced",IF(F5<0,"Check: overpaid",IF(F5=0,"Paid",IF(E5>0,"Part paid",IF(E5<0,"Check: payments below zero","Unpaid")))))))))))`
- Invoices J8: `=IF($J$5<>"OK","",ROUND(J6-J7,2))` with J6 `ROUND(SUMIFS(D5:D1004,C5:C1004,"<"&B1+1),2)` and J7 `ROUND(SUMIFS(Payments!$C$5:$C$2004,Payments!$B$5:$B$2004,"<"&B1+1),2)` (both inside the same IF guard)
- Invoices J12: `=IF($J$5<>"OK","",ROUND(J8-(J9-J10-J11),2))`
- Invoices J16: `=IF($J$5<>"OK","Check",IF(AND(J12=0,J13=0,J14=0,J15="OK"),"OK","Check"))`
- Payments D5: `=IF(AND(TRIM(A5&"")="",B5="",C5=""),"",IF(TRIM(A5&"")="","Check: no invoice no.",IF(NOT(ISNUMBER(B5)),"Check: date blank or text",IF(NOT(ISNUMBER(C5)),"Check: amount blank or text",IF(SUMPRODUCT(--(Invoices!$A$5:$A$1004=A5))=0,"Check: not on the invoice list",IF(INT(B5)<INT(N(INDEX(Invoices!$C$5:$C$1004,MATCH(A5,Invoices!$A$5:$A$1004,0)))),"Paid before invoice date",IF(C5<0,"Refund or credit","OK")))))))`
- Payments E5: `=IF(ISNUMBER(B5),EOMONTH(B5,0),"")`

Short forms for the post:
- Month end: `=EOMONTH($B$1,ROW()-5)`
- Invoiced: `=SUMIFS(Invoices!D:D,Invoices!C:C,">="&EOMONTH(A5,-1)+1,Invoices!C:C,"<"&A5+1)` (Collected: same on Payments!C and Payments!B)
- Open at month end: `=ROUND(SUMIFS(Invoices!D:D,Invoices!C:C,"<"&A5+1)-SUMIFS(Payments!C:C,Payments!B:B,"<"&A5+1),2)`
- Paid by the as-of date: `=SUMIFS(Payments!C:C,Payments!A:A,A5,Payments!B:B,"<"&$B$1+1)`
- Open per invoice: `=IF(C5>=$B$1+1,"",ROUND(D5-E5,2))`
(The template uses fixed ranges $D$5:$D$1004 / $C$5:$C$2004, not whole columns; the short forms are for reading only.)

## Sample rows (fictional)
Invoices (A | B | C | D):
| 1001 | Cedar & Pine Realty | 09/08/2026 | $1,200.00 |
| 1002 | Lakeside Yoga | 09/22/2026 | $850.00 |
| 1003 | Juniper Bakery | 10/06/2026 | $600.00 |
| 1004 | Main St. Gifts | 10/20/2026 | $1,500.00 |
| 1005 | Harbor Dental | 11/16/2026 | $975.50 |
| 1006 | Birch Studio | 12/01/2026 | $2,250.00 |
| 1007 | Fox Hollow Farm | 12/14/2026 | $320.00 |
| 1008 | Northgate Brewing | 01/05/2027 | $1,800.00 |

Payments (A | B | C):
| 1001 | 10/05/2026 | $1,200.00 |
| 1002 | 10/21/2026 | $400.00 |
| 1003 | 11/03/2026 | $600.00 |
| 1002 | 12/02/2026 | $450.00 |
| 1008 | 12/20/2026 | $500.00 (deposit, flagged Paid before invoice date) |
| 1007 | 12/28/2026 | $320.00 |
| 1006 | 12/31/2026 3:00 PM | $1,000.00 |
| 1004 | 01/08/2027 | $1,500.00 |

## Numbers the post may quote (LibreOffice recalculation of the shipped file)
Months (B1 09/01/2026): month end | invoiced | collected | open | change
- 09/30/2026 | $2,050.00 | $0.00 | $2,050.00 | $2,050.00
- 10/31/2026 | $2,100.00 | $1,600.00 | $2,550.00 | $500.00
- 11/30/2026 | $975.50 | $600.00 | $2,925.50 | $375.50
- 12/31/2026 | $2,570.00 | $2,270.00 | **$3,225.50** | $300.00
- 01/31/2027 | $1,800.00 | $1,500.00 | $3,525.50 | $300.00
- 02/28/2027 to 08/31/2027 | $0.00 | $0.00 | $3,525.50 | $0.00
- H6 $0.00; H7 = H8 $9,495.50; H9 = H10 $5,970.00; H11 $3,525.50; H12 12/31/2026; H13 $3,225.50; H14 $3,225.50; H15 OK; H16 OK.

Invoices (B1 12/31/2026): E / F / G
- 1001 $1,200.00 / $0.00 / Paid; 1002 $850.00 / $0.00 / Paid; 1003 $600.00 / $0.00 / Paid
- 1004 $0.00 / **$1,500.00** / Unpaid (paid in full 01/08/2027, after the as-of date)
- 1005 $0.00 / **$975.50** / Unpaid
- 1006 $1,000.00 / **$1,250.00** / Part paid (the 3:00 PM 12/31 payment counts)
- 1007 $320.00 / $0.00 / Paid
- 1008 $500.00 / (blank) / Not yet invoiced
- J6 $7,695.50; J7 $4,470.00; **J8 $3,225.50**; J9 $3,725.50; J10 $500.00; J11 $0.00; **J12 $0.00**; J13 0; J14 0; J15 OK; **J16 OK**.

Payments: H5 8 rows; H6 $5,970.00; H7 0; H8 1 (the 1008 deposit); H9 0; H10 0; H11 OK. Counted in month: the 12/31/2026 3:00 PM payment shows 12/31/2026.

Why per-invoice $3,725.50 vs month table $3,225.50: the $500.00 deposit for invoice 1008 (dated 01/05/2027) was paid 12/20/2026; the month table subtracts it at 12/31, the per-invoice list does not list 1008 yet. J8 = J9 - J10 - J11 ties it.

## Replacements for the hooks' "to confirm" items
- `"<"&A5+1` and `">="&EOMONTH(A5,-1)+1`: confirmed, Months B5/C5/D5 (row 5 = first month, 09/30/2026).
- Opening formula `=ROUND(SUMIFS(Invoices!D:D,Invoices!C:C,"<"&A5+1)-SUMIFS(Payments!C:C,Payments!B:B,"<"&A5+1),2)`: confirmed as the short form of Months D5 (real cell uses $D$5:$D$1004, $C$5:$C$1004, $C$5:$C$2004, $B$5:$B$2004, inside `IF(A5="","",...)`). For December the cell is **D8**.
- Month ends `=EOMONTH($B$1,ROW()-5)`: confirmed (Months A5, inside `IF($H$5<>"OK","",...)`).
- $3,225.50 owed on 12/31/2026: confirmed (Months D8, Invoices J8). $1,500.00 invoice paid 01/08/2027: confirmed (invoice 1004, Main St. Gifts).
- Aging rule hid $1,500.00 and $1,250.00: confirmed. Note the probe's $1,295.50 for the aging rule only occurs with the text "1007" payment trap; on the clean shipped sample the aging rule gives $975.50 (see traps). By payment date: $3,725.50 per invoice (clean), $4,045.50 with the text 1007.
- $1,000.00 at 3:00 PM double count, $6,970.00 vs $5,970.00: confirmed in a scratch copy (January collected $2,500.00 instead of $1,500.00).
- `"<="&A5` gives $4,225.50 at 12/31/2026: confirmed in a scratch copy.

## Traps (LibreOffice results, scratch copies of the template)
1. Start `">"&EOMONTH(A5,-1)` (Months C): Dec $2,270.00, Jan $2,500.00, 12-month collected $6,970.00 vs $5,970.00 of payments; Months CHECK Check.
2. End `"<="&A5` (Months D): open 12/31/2026 $4,225.50 instead of $3,225.50; Months CHECK Check (H13 $4,225.50 vs H14 $3,225.50).
3. End `"<="&A5` on Collected: Dec $1,270.00 instead of $2,270.00, sum $4,970.00; CHECK Check.
4. Payment invoice no. typed as text "1007": Flag "Check: not on the invoice list"; invoice 1007 Unpaid, $320.00 open; J9 $4,045.50, J10 $500.00, J11 $320.00, J12 $0.00; Payments CHECK, Invoices CHECK and Months CHECK all Check; month table still $3,225.50 at 12/31/2026.
5. Reverse: invoice no. typed as text "1007", payment the number 1007: SUMIFS with the text criterion matched the number (invoice 1007 Paid), but the Flag says not on the invoice list, J11 $320.00, J12 $320.00, CHECK Check. Both as text "1007": matched, CHECK OK. Text keys differing only in case ("INV-1007" vs "inv-1007") matched. A trailing space in a payment key ("INV-9 ") did not match (Flag Check).
6. Aging rule `IF(COUNTIF(Payments!A,A5)>0,0,D5)` at 12/31/2026: $975.50 on the clean sample, $1,295.50 with the text "1007" payment (COUNTIF(...,1007) returned 0 for the text cell), against $3,725.50 by payment date.
7. 0.30 invoice paid 0.10 + 0.20 without ROUND: difference 0 in LibreOffice, Paid (no float trouble seen; ROUND kept anyway).

## How to use tab (text in the file, 11 numbered lines)
Title "Tidy Tabs: Invoiced vs Collected by Month, and What Was Still Owed at Each Month End". 1 Invoices A5:D1004 input, sample 8 invoices 09/08/2026 to 01/05/2027. 2 Payments A5:C2004, one row per payment, part payments own rows, time of day fine, sample 8 payments incl. $1,000.00 at 3:00 PM on 12/31/2026. 3 Months B1 any date in the first month, A5:A16 `=EOMONTH($B$1,ROW()-5)`. 4 Invoiced B5 full formula; Collected same window; why `>=` day after last month end and `<` next day. 5 Open D5 full formula; later payment never lowers an earlier month end; 12/31/2026 $3,225.50 though 1004 paid 01/08/2027. 6 Invoices B1 typed as-of date (no TODAY), E/F/G meaning and Status list. 7 J8 vs J9, J10 deposit, J11 unmatched, J12 should be $0.00. 8 Payments Flag list and Counted in month. 9 CHECK on each tab. 10 Type invoice numbers the same way on both tabs, no * ? ~; a negative payment raises the open amount. 11 Not a receivables figure for taxes or books; cash vs accrual, bad debts and write-offs not covered. Then "Checked in LibreOffice Calc only; not opened in Excel or Google Sheets." and "Google Sheets: File > Import > Upload this .xlsx."

## Print
US Letter: Months, Invoices, Payments landscape, fit to 1 page wide, row 4 repeated; How to use portrait. PDF export 81 pages (Invoices and Payments print all formula rows), no error text.

## Topic 2
# Handoff 02: tidy-tabs-bank-statement-reconciliation.xlsx

Post: 2026-11-30-team-02-reconcile-check-register-to-bank-statement-outstanding-checks-deposits-in-transit-sumifs-trim-excel-google-sheets
Builder: `bank_statement_reconciliation()` (snippet SCR/builders/02_bank_statement_reconciliation.py, constants `BSR_REG_LAST = 1004`, `BSR_LIST_FIRST = 6`, `BSR_LIST_LAST = 35`, helper `_bsr_sample_register`). Every value below was recalculated in LibreOffice Calc 24.2.7.2 (headless) and read back; nothing was opened in Excel or Google Sheets.

**The numbers changed from the topics/hooks file.** The probe used a different made-up statement. Use these, not $2,769.65 / $3,104.65:
- statement ending balance **$2,886.10**, register balance on 12/31/2026 **$3,221.10**, outstanding check 1043 **$145.00**, deposit in transit **$480.00**, adjusted bank balance **$3,221.10**, Difference **$0.00**.
- Walk: $2,886.10 + $480.00 - $145.00 = $3,221.10.

## Tabs (in this order)
1. **Register** (landscape). Notes in A1:A2, headers row 4, input rows 5 to 1004 (yellow A:E), gray formulas F:I.
   - A Date | B Description (check no.) | C Payment | D Deposit | E Cleared (type C) | F Balance | G Cleared? | H Reconcile as | I Open item #
   - E has a dropdown with C (warning style: another value is allowed after a warning).
   - Orange row = outstanding payment or deposit in transit; gray text = dated after the statement; red G/H = Check.
2. **Reconcile** (landscape, one page). Settings B1:B3 (yellow), B4 Settings check, reconciliation A5:C19, hints A21:C25, counts and CHECK A27:B38, open-item list E5:I36.
3. **How to use** (last, portrait, 12 numbered lines).

## Key cells and exact formula text
Register row 5 (filled down to 1004):
- F5 Balance: `=IF(G5="","",ROUND(N(Reconcile!$B$1)+SUM(D$5:D5)-SUM(C$5:C5),2))`
- G5 Cleared? (the key): `=IF(AND(A5="",TRIM(B5)="",C5="",D5="",TRIM(E5)=""),"",IF(NOT(ISNUMBER(A5)),"Check: date blank or text",IF(AND(C5="",D5=""),"Check: no amount",IF(AND(C5<>"",D5<>""),"Check: payment and deposit on one row",IF(OR(AND(C5<>"",NOT(ISNUMBER(C5))),AND(D5<>"",NOT(ISNUMBER(D5)))),"Check: amount is text",IF(OR(N(C5)<0,N(D5)<0),"Check: amount below 0",IF(UPPER(TRIM(E5))="C","Cleared",IF(TRIM(E5)="","Not cleared","Check mark: type C or leave blank"))))))))`
  - Short form for the post: `=IF(UPPER(TRIM(E5))="C","Cleared",IF(TRIM(E5)="","Not cleared","Check mark"))` (the template adds the row checks in front).
- H5 Reconcile as: `=IF(OR(Reconcile!$B$4<>"OK",G5="",LEFT(G5,5)="Check"),"",IF(A5>=Reconcile!$B$2+1,IF(G5="Cleared","Check: marked C, dated after the statement","After the statement (left out)"),IF(G5="Cleared","Cleared",IF(C5<>"","Outstanding payment","Deposit in transit"))))`
- I5 Open item #: `=IF(OR(H5="Outstanding payment",H5="Deposit in transit"),MAX(I$4:I4)+1,"")`

Reconcile:
- B1 Opening balance (last reconciled) $2,500.00; B2 Statement end date 12/31/2026; B3 Statement ending balance $2,886.10 (typed).
- B4 `=IF(AND(ISNUMBER(B1),ISNUMBER(B2),ISNUMBER(B3)),IF(AND(B2>=1,B2=INT(B2)),"OK","Check"),"Check")`
- B6 `=IF($B$4<>"OK","",B1)`
- B7 deposits to date `=IF($B$4<>"OK","",ROUND(SUMIFS(Register!$D$5:$D$1004,Register!$A$5:$A$1004,"<"&$B$2+1),2))`
- B8 payments to date: same on column C.
- B9 Register balance on the end date `=IF($B$4<>"OK","",ROUND(B6+B7-B8,2))`
- B11 `=IF($B$4<>"OK","",B3)`
- B12 Deposits in transit `=IF($B$4<>"OK","",ROUND(SUMIFS(Register!$D$5:$D$1004,Register!$G$5:$G$1004,"Not cleared",Register!$A$5:$A$1004,"<"&$B$2+1),2))`
- B13 Outstanding payments `=IF($B$4<>"OK","",ROUND(SUMIFS(Register!$C$5:$C$1004,Register!$G$5:$G$1004,"Not cleared",Register!$A$5:$A$1004,"<"&$B$2+1),2))`
  - Short form: `=SUMIFS(Register!$C$5:$C$1004,Register!$G$5:$G$1004,"Not cleared",Register!$A$5:$A$1004,"<"&$B$2+1)`
- B14 Adjusted bank balance `=IF($B$4<>"OK","",ROUND(B11+B12-B13,2))`
- B16 Difference (adjusted bank minus register) `=IF($B$4<>"OK","",ROUND(B14-B9,2))`
  - Short form for the opening: `=ROUND(B14-B9,2)`, where B14 = statement balance + deposits in transit - outstanding payments and B9 = register balance on the end date.
- B17 Result `=IF($B$4<>"OK","Check settings",IF(B16=0,IF(B33+B34>0,"Balanced, but "&(B33+B34)&" Register row(s) show Check","OK: balanced"),"Off by "&TEXT(ABS(B16),"$#,##0.00")))`
- B18 Cleared balance (second way) `=IF($B$4<>"OK","",ROUND(B1+SUMIFS(D,G,"Cleared",A,"<"&$B$2+1)-SUMIFS(C,G,"Cleared",A,"<"&$B$2+1),2))` (full ranges $5:$1004); B19 `=ROUND(B3-B18,2)`.
- B22 Which side is higher (text), B23 rows up to B2 with exactly ABS(B16) (COUNTIFS on C and D), B24 rows with half of it, B25 `=IF(OR($B$4<>"OK",N(B16)=0),"",IF(MOD(ROUND(ABS(B16)*100,0),9)=0,"Yes","No"))`.
- B28 rows filled, B29 Cleared, B30 Outstanding payments, B31 Deposits in transit, B32 After the end date, B33 marked C after the end date, B34 rows showing Check, B35 of those a mark other than C, B36 open items beyond 30, B37 typed below row 1004.
- B38 CHECK `=IF(AND(B4="OK",B33=0,B34=0,B37=0,N(B16)=0,B16<>""),"OK","Check")`
- E6:I35 list of the first 30 not-cleared items up to B2 (#, Date, Description, Outstanding payment, Deposit in transit) via INDEX/MATCH on Register I; H36/I36 totals.

## Sample data (fictional candle shop, December 2026)
Reconcile B1 $2,500.00, B2 12/31/2026, B3 $2,886.10.

| Row | Date | Description | Payment | Deposit | Cleared | Balance (F) | H |
|---|---|---|---|---|---|---|---|
| 5 | 12/01/2026 | Etsy payout | | $412.80 | C | $2,912.80 | Cleared |
| 6 | 12/03/2026 | Check 1041, Prairie Wax Supply | $386.40 | | C | $2,526.40 | Cleared |
| 7 | 12/05/2026 | Deposit, Saturday market cash | | $640.00 | c | $3,166.40 | Cleared |
| 8 | 12/08/2026 | Check 1042, Glass jars and lids | $512.75 | | C | $2,653.65 | Cleared |
| 9 | 12/10/2026 | Debit card, shipping labels | $96.35 | | C | $2,557.30 | Cleared |
| 10 | 12/15/2026 | Etsy payout | | $735.20 | C | $3,292.50 | Cleared |
| 11 | 12/18/2026 | Check 1043, Holiday market booth fee | $145.00 | | (blank) | $3,147.50 | Outstanding payment (#1) |
| 12 | 12/20/2026 | Check 1044, Gift boxes and tissue | $75.00 | | "C " (C + space) | $3,072.50 | Cleared |
| 13 | 12/22/2026 | Shopify payout | | $318.60 | C | $3,391.10 | Cleared |
| 14 | 12/28/2026 | Check 1045, Studio rent share | $650.00 | | C | $2,741.10 | Cleared |
| 15 | 12/30/2026 | Deposit, holiday market cash | | $480.00 | (blank) | $3,221.10 | Deposit in transit (#2) |
| 16 | 01/02/2027 | Check 1046, Cotton wicks | $88.20 | | (blank) | $3,132.90 | After the statement (left out) |

## Numbers the post may quote (LibreOffice recalculation of the template)
- B6 $2,500.00, B7 deposits to 12/31 $2,586.60, B8 payments to 12/31 $1,865.50, **B9 register balance $3,221.10**.
- B11 $2,886.10, **B12 $480.00**, **B13 $145.00**, **B14 $3,221.10**, **B16 $0.00**, B17 "OK: balanced", B18 $2,886.10, B19 $0.00.
- Counts: 12 rows filled, 9 cleared, 1 outstanding payment, 1 deposit in transit, 1 after the end date, 0 Check rows, CHECK OK.
- Open list: 1, 12/18/2026, Check 1043, Holiday market booth fee, $145.00; 2, 12/30/2026, Deposit, holiday market cash, $480.00. Totals $145.00 / $480.00.
- Check 1046 (01/02/2027, $88.20) is in neither side; the Register balance column runs on to $3,132.90 for it.

## Replacements for the hooks' "to confirm"
- Opening `=ROUND(B3+in_transit-outstanding-book_balance,2)` -> the template does it in two cells: Reconcile B14 `=ROUND(B11+B12-B13,2)` and B16 `=ROUND(B14-B9,2)`. Numbers: $2,886.10 + $480.00 - $145.00 = $3,221.10 = register $3,221.10, Difference $0.00 (not $2,769.65 / $3,104.65).
- `UPPER(TRIM(E5))="C"` -> inside Register G5 (formula above).
- `=SUMIFS(Register!C:C,Register!G:G,"Not cleared",Register!A:A,"<"&B2+1)` -> Reconcile B13 uses rows 5 to 1004, not whole columns: `=SUMIFS(Register!$C$5:$C$1004,Register!$G$5:$G$1004,"Not cleared",Register!$A$5:$A$1004,"<"&$B$2+1)` (wrapped in IF/ROUND). Deposits in transit is B12, the same on column D. One check $145.00, one deposit $480.00; check 1046 dated 01/02/2027 stays out.

## Traps (scratch copy of the sample, LibreOffice Calc 24.2.7.2 only)
- Bare `=ROUND(SUMIFS(Register!$C$5:$C$1004,Register!$E$5:$E$1004,"<>C",Register!$A$5:$A$1004,"<"&$B$2+1),2)`: **$220.00** (check 1043 $145.00 + check 1044 "C " $75.00); deposits with the same criterion $480.00; Difference **-$75.00**. The template gives $145.00 and $0.00. The lowercase "c" (row 7) was treated as C by `"<>C"` (case-insensitive), the "C " was not.
- `=COUNTIF(Register!$E$5:$E$1004,"C")` gave **8** (7 "C" + the "c"; not the "C "); `=SUMPRODUCT(EXACT(Register!$E$5:$E$1004,"C")*1)` gave **7**.
- `"<="&$B$2` instead of `"<"&$B$2+1`: with an added $20.00 debit card row at 12/31/2026 3:00 PM, payments to date came out $1,865.50 instead of $1,885.50 (the 3:00 PM row dropped out).
- Mark variants on check 1043 (template, all LibreOffice): "c", "C ", " C", "c " count as Cleared; "x", "X", "CC", the number 1, a check mark character, "C" followed by a Tab, "C" followed by a non-breaking space show "Check mark: type C or leave blank" (TRIM does not remove a Tab or non-breaking space), the row leaves both sides, Difference $145.00, CHECK Check.

## Edge results worth a Troubleshooting line (LibreOffice)
- Bank fee of $12.00 on the statement, not in the register (B3 $2,874.10): Difference -$12.00, B17 "Off by $12.00", B22 "Register side: a fee or payment not in the register?". Adding "Bank service fee" 12/31/2026 $12.00 marked C: Difference $0.00, register balance $3,209.10.
- Interest $1.37 missing: Difference $1.37, B22 "Bank side: a deposit or interest not in the register?".
- Transposed: bank paid $517.25 on the $512.75 check (B3 $2,881.60): Difference -$4.50, B25 "Yes" (divisible by 9).
- Shopify $318.60 typed in Payment instead of Deposit: Difference $637.20, B24 = 1 (one row with half of it), B25 "Yes" (637.20 is 63,720 cents, divisible by 9; coincidence, do not present it as the transposition sign here).
- Check 1043 marked C although not on the statement: Difference $145.00, B23 = 1 (one row with exactly that amount).
- Check 1046 (01/02/2027) marked C: H "Check: marked C, dated after the statement", B33 1, Difference still $0.00, B17 "Balanced, but 1 Register row(s) show Check", CHECK Check.
- Outstanding check amount typed as text "145.00": G "Check: amount is text", left out of both sides, Difference $0.00 but B17 "Balanced, but 1 Register row(s) show Check", CHECK Check. (This is why B17 was changed; see brief.)
- Voided check typed as $0.00: listed as an outstanding payment of $0.00 when not marked; Difference unchanged.
- Entry at 12/31/2026 3:00 PM counts on 12/31; an entry at 01/01/2027 12:00 AM is after the statement.
- Two statements in one register (January rows added, B2 01/31/2027): works by changing B2 and B3 and marking January's cleared items.
- More than 30 open items: the list shows 30, B36 shows how many more (orange); CHECK can still be OK, so H36/I36 then differ from B12/B13.

## How to use tab (summary)
12 numbered lines: settings B1:B3; Register input A5:E1004 and the Balance formula; G5 key with UPPER(TRIM(E5))="C"; why the key ("C " trap, $220.00 / -$75.00, LibreOffice); B9 and B7 with the `"<"&$B$2+1` end-date cut; B13/B12/B14; B16 Difference, B18/B19 second way and B17 Result wording; items after the end date in gray and marked-C-after Check; Register H and the E6:I35 list; what to do when the Difference is not $0.00 (add a fee/interest row, B23/B24/B25 hints, transposed digits post); CHECK B38 and next month; arithmetic only, not accounting advice, no bank import. Ends with "Checked in LibreOffice Calc only; not opened in Excel or Google Sheets." and "Google Sheets: File > Import > Upload this .xlsx."

## Topic 3
# Handoff 03: tidy-tabs-lookup-across-supplier-tabs.xlsx

Post: 2026-11-30-team-03-look-up-sku-across-multiple-supplier-tabs-which-tab-iferror-vlookup-indirect-excel-google-sheets
Builder function: `lookup_across_supplier_tabs()` (helper `_lat_build`, constants `LAT_TAB_LAST = 500`, `LAT_LOOKUP_LAST = 104`, `LAT_SAMPLE_TABS`, `LAT_SAMPLE_LOOKUPS`), snippet in SCR/builders/03_lookup_across_supplier_tabs.py.
All values below were recalculated in LibreOffice Calc 24.2.7.2 (headless) only. Nothing was opened in Excel or Google Sheets. Sample suppliers, items and prices are fictional (say so once).

## Tabs (in order)
Lookup, Supplier A, Supplier B, Supplier C, Tabs, How to use (last, portrait). Other tabs print landscape, US Letter, fit to one page wide.

- **Supplier A / B / C**: row 1 header SKU | Item | Price; A2:C500 yellow (paste each supplier's list as it came). E1 note.
- **Tabs**: A2:A4 yellow = tab names in search order (Supplier A, Supplier B, Supplier C). B Status, C SKUs on the tab, D Stored as numbers, E Stored as text, F Text SKUs with extra spaces, G Typed below row 500 (not read). Checks read rows 2 to 11. Note in A13; summary A15:B18 (Tab names to fix, Tabs found, Rows typed below row 500 on the tabs, CHECK in B18).
- **Lookup**: A5:A104 yellow (SKUs to look up). Row 3 = tab names (B3:D3 and again J3:L3, from Tabs). Header row 4. Columns:
  A SKU | B:D Found on this tab (1 = yes) | E Tabs found | F First tab with the SKU | G Item (first tab) | H Price (first tab) | I On 2+ tabs | J:L Price on this tab | M Lowest list price | N Tab with the lowest price | O IFERROR chain (no INDIRECT) | P Rows counted, all tabs | Q Same text after TRIM, all tabs | R Status. Summary T4:U14 (CHECK in U14).

## Exact formulas (row 5; copied down to row 104)
- B3: `=IF(Tabs!$A$2="","",Tabs!$A$2)` (C3 Tabs!$A$3, D3 Tabs!$A$4; J3:L3 the same)
- B5: `=IF(OR($A5="",B$3=""),"",IFERROR(IF(COUNTIF(INDIRECT("'"&B$3&"'!$A$2:$A$500"),$A5)>0,1,0),"Check"))`
  - short form for the post: `=IF(COUNTIF(INDIRECT("'"&B$3&"'!$A$2:$A$500"),$A5)>0,1,0)`; core: `=COUNTIF(INDIRECT("'"&B$3&"'!$A$2:$A$500"),$A5)`
- E5: `=IF($A5="","",SUM(B5:D5))` (short: `=SUM(B5:D5)`)
- F5: `=IF($A5="","",IF(E5=0,"Not found",INDEX($B$3:$D$3,MATCH(1,B5:D5,0))))` (short: `=IF(E5=0,"Not found",INDEX($B$3:$D$3,MATCH(1,B5:D5,0)))`)
- G5: `=IF(N(E5)=0,"",IFERROR(INDEX(INDIRECT("'"&F5&"'!$B$2:$B$500"),MATCH($A5,INDIRECT("'"&F5&"'!$A$2:$A$500"),0))&"","Check"))`
- H5: `=IF(N(E5)=0,"",IFERROR(INDEX(INDIRECT("'"&F5&"'!$C$2:$C$500"),MATCH($A5,INDIRECT("'"&F5&"'!$A$2:$A$500"),0)),"Check"))`
  - short: `=INDEX(INDIRECT("'"&F5&"'!$C$2:$C$500"),MATCH($A5,INDIRECT("'"&F5&"'!$A$2:$A$500"),0))`
- I5: `=IF(N(E5)>1,"On 2+ tabs","")`
- J5: `=IF(N(B5)<>1,"",IFERROR(INDEX(INDIRECT("'"&B$3&"'!$C$2:$C$500"),MATCH($A5,INDIRECT("'"&B$3&"'!$A$2:$A$500"),0)),"Check"))` (K5 uses C, L5 uses D)
- M5: `=IF(COUNT(J5:L5)=0,"",MIN(J5:L5))`
- N5: `=IF(M5="","",INDEX($B$3:$D$3,MATCH(M5,J5:L5,0)))` (a tie goes to the first tab in the list)
- O5: `=IF($A5="","",IFERROR(VLOOKUP($A5,'Supplier A'!$A$2:$C$500,3,FALSE),IFERROR(VLOOKUP($A5,'Supplier B'!$A$2:$C$500,3,FALSE),IFERROR(VLOOKUP($A5,'Supplier C'!$A$2:$C$500,3,FALSE),"Not found"))))`
  - short: `=IFERROR(VLOOKUP(A5,'Supplier A'!$A$2:$C$500,3,FALSE),IFERROR(VLOOKUP(A5,'Supplier B'!$A$2:$C$500,3,FALSE),IFERROR(VLOOKUP(A5,'Supplier C'!$A$2:$C$500,3,FALSE),"Not found")))`
- P5: sum over the three tabs of `IF(B$3="",0,IFERROR(COUNTIF(INDIRECT("'"&B$3&"'!$A$2:$A$500"),$A5),0))`
- Q5: `=IF($A5="","",IF(TRIM($A5&"")="",0, ...))` with, per tab, `IF(B$3="",0,IFERROR(SUMPRODUCT((TRIM(INDIRECT("'"&B$3&"'!$A$2:$A$500")&"")=TRIM($A5&""))*1),0))` (text compare after TRIM, so the number 1001 and the text "1001" match here, and "FO-LAV " matches FO-LAV)
- R5 Status, first rule that applies: blank / "Check: SKU is only spaces" / "Check: tab name (see the Tabs tab)" / "Check: * ? ~ < > or = in the SKU" / (E5=0) "Not found as typed: number vs text or extra spaces" if Q5>0, else "Not found" / "Check: counted but not matched (number vs text)" / "Check: price blank, 0 or text" / "Check: on one tab more than once (first row used)" (P5>E5) / "Check: also on a tab with extra spaces or as text vs number" (Q5>P5) / "OK".
- Tabs B2: `=IF(A2="","",IF(COUNTIF($A$2:$A$11,A2)>1,"Check: listed twice",IF(ISREF(INDIRECT("'"&A2&"'!A1")),"OK",IF(ISNUMBER(FIND("'",A2)),"Check: type the apostrophe twice","Check: no tab with this name"))))`
- Tabs C2 `=IF(B2<>"OK","",COUNTA(INDIRECT("'"&A2&"'!$A$2:$A$500")))`; D2 `SUMPRODUCT(ISNUMBER(...)*1)`; E2 `SUMPRODUCT(ISTEXT(...)*1)`; F2 ISTEXT and LEN<>LEN(TRIM); G2 COUNTA of `$A$501:$C$5000`.
- Summary (Lookup T:U): U4 SKUs on the list `=COUNTA(A5:A104)`; U5 Found, status OK; U6 Not found `=COUNTIF(F5:F104,"Not found")`; U7 Of those, number vs text or extra spaces `=COUNTIF(R5:R104,"Not found as typed*")`; U8 SKUs typed as numbers that a tab has as text `=SUMPRODUCT(ISNUMBER(A5:A104)*ISNUMBER(E5:E104)*(E5:E104=0)*(Q5:Q104>0))`; U9 On 2+ tabs; U10 Rows showing Check; U11 IFERROR chain price differs from the first-tab price; U12 Typed below row 104; U13 `=Tabs!$B$18`; U14 CHECK `=IF(AND(U7=0,U10=0,U12=0,U13="OK"),"OK","Check")`.
- Formula text is kept as typed after the LibreOffice xlsx round trip (checked in the sheet XML); 0 `_xlfn`.

## Sample data (fictional candle maker, January restock)
Supplier A: WX-100 Soy wax flakes, 10 lb $32.50 | TIN-4 Candle tin, 4 oz, silver $0.85 | TIN-8 Candle tin, 8 oz, silver $1.10 | WICK-2 Cotton wicks, 6 in (100) $7.25 | DYE-RED Candle dye chips, red $4.60
Supplier B: JAR-8 Amber glass jar, 8 oz $1.45 | "1001" (stored as text) Kraft gift box, small $0.62 | JAR-12 Amber glass jar, 12 oz $1.95 | LID-58 Black metal lid, 58 mm $0.35 | LBL-RND Round labels, 2 in (250) $12.40
Supplier C: WICK-6 Wooden wicks, 6 in (50) $9.75 | TIN-4 Candle tin, 4 oz $0.79 | "FO-LAV " (trailing space) Lavender fragrance oil, 16 oz $18.90 | CW-10 Coconut wax blend, 10 lb $41.00 | WARN-1 Warning labels (500) $8.80
Lookup A5:A12: WX-100, JAR-8, WICK-6, TIN-4, 1001 (typed as a number), LID-70, jar-8, FO-LAV

## Recalculated results (LibreOffice Calc 24.2.7.2)
| Row | SKU | B:D | Tabs found | First tab | Item | Price | On 2+ | Lowest / tab | IFERROR chain | Status |
|---|---|---|---|---|---|---|---|---|---|---|
| 5 | WX-100 | 1 0 0 | 1 | Supplier A | Soy wax flakes, 10 lb | $32.50 | | $32.50 Supplier A | $32.50 | OK |
| 6 | JAR-8 | 0 1 0 | 1 | Supplier B | Amber glass jar, 8 oz | $1.45 | | $1.45 Supplier B | $1.45 | OK |
| 7 | WICK-6 | 0 0 1 | 1 | Supplier C | Wooden wicks, 6 in (50) | $9.75 | | $9.75 Supplier C | $9.75 | OK |
| 8 | TIN-4 | 1 0 1 | 2 | Supplier A | Candle tin, 4 oz, silver | $0.85 | On 2+ tabs | $0.79 Supplier C (J8 $0.85, L8 $0.79) | $0.85 | OK |
| 9 | 1001 (number) | 0 0 0 | 0 | Not found | | | | | Not found | Not found as typed: number vs text or extra spaces (Q9 = 1) |
| 10 | LID-70 | 0 0 0 | 0 | Not found | | | | | Not found | Not found |
| 11 | jar-8 | 0 1 0 | 1 | Supplier B | Amber glass jar, 8 oz | $1.45 | | $1.45 Supplier B | $1.45 | OK |
| 12 | FO-LAV | 0 0 0 | 0 | Not found | | | | | Not found | Not found as typed: number vs text or extra spaces (Q12 = 1) |

Summary: U4 8 SKUs, U5 5 OK, U6 3 Not found, U7 2 of those number vs text or extra spaces, U8 1 SKU typed as a number that a tab has as text, U9 1 on 2+ tabs, U10 0 Check rows, U11 0, U12 0, U13 OK, **U14 CHECK = Check** (because of 1001 and FO-LAV; LID-70 alone would not make it Check).
Tabs: each tab 5 SKUs, 0 stored as numbers, 5 as text; Supplier C has 1 text SKU with extra spaces (F4 = 1); Tab names to fix 0, Tabs found 3, Tabs CHECK (B18) OK.

Numbers the post may quote: TIN-4 $0.85 (Supplier A, first tab, also the IFERROR chain result) and $0.79 (Supplier C, lowest list price); WX-100 $32.50 Supplier A; JAR-8 and jar-8 $1.45 Supplier B; WICK-6 $9.75 Supplier C; 1001 as a number Not found although "1001" (text, Kraft gift box, small, $0.62) is on Supplier B; LID-70 Not found; FO-LAV Not found although "FO-LAV " ($18.90) is on Supplier C; 8 SKUs, 5 OK, 3 Not found, 2 of them number-vs-text or spaces, 1 on 2+ tabs.

## Replacements for the hooks' "to confirm" items
- Opening (chosen): `=COUNTIF(INDIRECT("'"&B$3&"'!$A$2:$A$500"),$A5)` is confirmed as the core of Lookup B5 (the cell wraps it as `IF(...>0,1,0)` with blank and missing-tab guards, full text above). TIN-4 Supplier A $0.85 and Supplier C $0.79 confirmed in the built template (H8/J8 $0.85, L8 $0.79, M8 $0.79, N8 Supplier C, I8 "On 2+ tabs"). Mark "probe" can become "LibreOffice recalculation of the template".
- Opening 2: the IFERROR chain is Lookup column O, exact text above with 'Supplier A', 'Supplier B', 'Supplier C' and `$A$2:$C$500`. O8 returned $0.85 for TIN-4 (confirmed); nothing in the chain shows $0.79.
- Opening 3: confirmed in the template: A9 = the number 1001, B9:D9 = 0 0 0, F9 Not found, O9 (VLOOKUP chain) Not found, Status "Not found as typed: number vs text or extra spaces"; scratch copy: `MATCH(A9,'Supplier B'!$A$2:$A$500,0)` no match, `VLOOKUP(A9,'Supplier B'!$A$2:$C$500,3,FALSE)` #N/A, `COUNTIF('Supplier B'!$A$2:$A$500,A9)` 0. All LibreOffice only.
- Title A, links and claims note stand as written. Add: lowercase jar-8 found JAR-8 in COUNTIF, MATCH and VLOOKUP (LibreOffice).

## Traps (LibreOffice Calc 24.2.7.2, scratch copy of the template, cells W5:W17)
- `=MIN(IFERROR(VLOOKUP(A8,'Supplier A'!...,3,FALSE),""),IFERROR(...B...,""),IFERROR(...C...,""))` for TIN-4: **#VALUE!** (MIN of "" text arguments). The same with 9E+99 instead of "": $0.79. That is why the template has one price column per tab (J:L) and MIN over those cells.
- `=COUNTIF(INDIRECT("'Suplier B'!$A$2:$A$500"),A6)` (misspelled tab): **#REF!**. The template wraps it in IFERROR and shows Check.
- `=VLOOKUP(A9,'Supplier B'!$A$2:$C$500,3,FALSE)` with A9 = number 1001: **#N/A**; `COUNTIF(...,A9)` 0; MATCH no match. `COUNTIF('Supplier B'!$A$2:$A$500,TEXT(A9,"0"))` = 1 (turning the number into text finds it).
- `COUNTIF('Supplier B'!$A$2:$A$500,"jar-8")` 1 and MATCH 1 (case ignored).
- `COUNTIF('Supplier C'!$A$2:$A$500,"FO-LAV")` 0; `"FO-LAV*"` 1 (the trailing space).
- `INDIRECT("'O'Neil Supply'!...")` with a single apostrophe: #REF!; with the apostrophe doubled (`O''Neil Supply`) it worked. The template's Tabs B says "Check: type the apostrophe twice". Note: Lookup F/N then show the name as typed (O''Neil Supply).
- `=SUMPRODUCT(COUNTIF(INDIRECT("'"&B3:D3&"'!$A$2:$A$500"),A8))` (array form seen on other sites): **998**, not 2, in LibreOffice. Not used in the template; do not recommend it from our test.
- Edge results from the test run (template formulas): text "0012" typed while a tab has the number 12: COUNTIF counted it (B = 1) but MATCH did not, so the row shows "Check: counted but not matched (number vs text)". Same for "1,002", " 1002", "1002 ", "12.0" against the number 1002/12. Text "1002" typed against the number 1002 matched in COUNTIF, MATCH and VLOOKUP (OK). Number 7 against text "007": Not found (Q 0, because "7" is not "007").
- Wildcards: typing `TIN*` counted TIN-4 and TIN-8 (On 2+ tabs, price $0.85); `AB?1` found AB-1; `*` matched every tab. Status flags any SKU with * ? ~ (or a leading < > =). `X~*Y` found X*Y. `<5` as a SKU: COUNTIF read it as "less than 5" (0) while VLOOKUP found the text "<5" ($1.00).
- Rename (simulated by script: sheet renamed and the direct VLOOKUP references updated the way an app does; INDIRECT text not updated): Supplier B renamed Wax Depot without updating Tabs: Tabs B3 "Check: no tab with this name", every Lookup row "Check: tab name (see the Tabs tab)", CHECK Check; the IFERROR chain still found JAR-8 $1.45. After typing Wax Depot in Tabs A3, every row was back to the sample results (Tabs OK). The rename itself was not done by hand in the GUI.

## How to use tab (13 points, short)
1 paste each supplier's list A:C rows 2 to 500; 2 Tabs list, retype a renamed tab, apostrophe twice; 3 Lookup A5:A104; 4 B5 formula and what INDIRECT does; 5 E5/F5 formulas; 6 G5/H5 formula, price from the first tab only; 7 On 2+ tabs, per-tab prices, lowest list price (not advice to switch); 8 column O IFERROR chain, follows a renamed tab but stops at the first tab (TIN-4 $0.85, no sign of $0.79); 9 Status and Not found as typed (1001, FO-LAV), fix by formatting SKU columns as Plain text before pasting and removing spaces; 10 other checks (counted but not matched, twice on one tab, blank/0 price, wildcards; case ignored, LibreOffice); 11 CHECK U14; 12 how to add a 4th tab (only a script-built 4-tab version was tested); 13 INDIRECT recalculates on every change. Ends: "Checked in LibreOffice Calc only; not opened in Excel or Google Sheets." and the Sheets import line.

## Not for the post
Anything about Excel or Google Sheets behavior (INDIRECT, case, wildcards, number vs text, the 998 array result); inserting a column by hand for a 4th tab (not done); renaming a tab in the GUI; more than 500 rows per tab or 100 lookups; price comparison as purchasing advice.

## Topic 4
# Handoff 04: tidy-tabs-retainer-rollover-hours.xlsx (LibreOffice Calc 24.2.7.2 only)

Slug: 2026-11-30-team-04-retainer-rollover-hours-with-cap-carried-in-overage-expired-min-max-sumif-excel-google-sheets
Download: `templates/tidy-tabs-retainer-rollover-hours.xlsx` (built by `retainer_rollover_hours()`, SCR/builders/04_retainer_rollover_hours.py).
tested_in: LibreOffice Calc 24.2.7.2 (headless recalculation; 246 workbooks, 808,848 cell comparisons, 0 mismatches). Not opened in Excel or Google Sheets.

## Tabs and cells
Tabs in order: **Months**, **Log**, **How to use** (last).

Months, settings (yellow, B1:B7):
| Cell | Label | Sample |
|---|---|---|
| B1 | Included hours per month | 10.00 |
| B2 | Most hours that roll over (the cap; 0 = no rollover) | 5.00 |
| B3 | Reset at year end (Yes/No, dropdown) | Yes |
| B4 | Opening carry (hours; blank = 0) | 0.00 |
| B5 | Overage rate ($/hour, optional; blank = hours only) | $85.00 |
| B6 | First month (any date in it; the sheet uses the 1st) | 07/01/2026 |
| B7 | Months to show (1 to 24) | 6 |

Months table: header row 9, one row per month in rows 10 to 33 (A Month | B Included | C Carried in | D Available | E Used | F Overage (hours) | G Unused | H Carry out (next month) | I Expired | J Overage to bill | K Note). Totals and checks in M8:N25: N9 Settings OK/Check, N10 months shown, N11 first month, N12 last month, N13 included, N14 opening carry, N15 used, N16 overage hours, N17 overage to bill, N18 expired, N19 carry out after the last month, N20 hours balance (should be 0.00), N21 Log rows showing Check, N22 Log rows outside the months shown, N23 hours on those rows, N24 rows typed below row 1004, N25 CHECK.

Log: inputs A5:C1004 (A Date, a time is fine | B Hours as a decimal | C Task), header row 4; D Month key, E Status, F Counted in a month shown?; summary H4:I10 (Rows OK, Hours on OK rows, Rows showing Check, OK rows outside the months shown, Earliest month, Latest month, Typed below row 1004).

## Exact formulas (row 10 = first month, row 11 = the next ones)
- Log D5 Month key: `=IF(E5="OK",DATE(YEAR(A5),MONTH(A5),1),IF(E5="","","Check"))`
- Log E5 Status: `=IF(AND(A5="",B5="",TRIM(C5)=""),"",IF(A5="","Check: no date",IF(NOT(ISNUMBER(A5)),"Check: date is text",IF(A5<1,"Check: date below 1",IF(B5="","Check: no hours",IF(NOT(ISNUMBER(B5)),"Check: hours are text",IF(B5<0,"Check: hours below 0",IF(ROUND(B5,2)<>B5,"Check: over 2 decimals","OK"))))))))`
- Log F5: `=IF(OR(E5<>"OK",Months!$N$9<>"OK"),"",IF(COUNTIF(Months!$A$10:$A$33,D5)>0,"Yes","No: outside the months shown"))`
- A10 Month: `=IF($N$9<>"OK","",DATE(YEAR($B$6),MONTH($B$6),1))`; A11: `=IF(OR(A10="",2>$B$7),"",DATE(YEAR(A10),MONTH(A10)+1,1))`
- B10 Included: `=IF(A10="","",$B$1)`
- C10 Carried in (first month): `=IF(A10="","",N($B$4))`; C11: `=IF(A11="","",H10)`
- D10 Available: `=IF(A10="","",ROUND(B10+C10,2))`
- E10 Used: `=IF(A10="","",ROUND(SUMIF(Log!$D$5:$D$1004,A10,Log!$B$5:$B$1004),2))`
- F10 Overage: `=IF(A10="","",MAX(0,ROUND(E10-D10,2)))`
- G10 Unused: `=IF(A10="","",MAX(0,ROUND(D10-E10,2)))`
- H10 Carry out: `=IF(A10="","",IF(AND($B$3="Yes",MONTH(A10)=12),0,MIN($B$2,G10)))`
- I10 Expired: `=IF(A10="","",ROUND(G10-H10,2))`
- J10 Overage to bill: `=IF(OR(A10="",$B$5=""),"",ROUND(F10*$B$5,2))`
- K10 Note: Overage / Overage; year-end reset / All hours used / Year-end reset: unused hours expire / Above the cap: some hours expire / Unused hours roll over.
- N20 Hours balance: `=IF(N10=0,"",ROUND(N13+N14-(N15-N16)-N18-N19,2))`
- N25 CHECK: `=IF(AND(N9="OK",N20=0,N21=0,N22=0,N24=0),"OK","Check")`

Short forms for the post (the hooks' "to confirm" items, all confirmed as written, cell references as in the template):
- carry out `=IF(AND($B$3="Yes",MONTH(A10)=12),0,MIN($B$2,G10))` (the hooks wrote row 6; the template's first month is row 10. In the template the formula is wrapped in `IF(A10="","",...)`.)
- unused `=MAX(0,ROUND(D10-E10,2))`, overage `=MAX(0,ROUND(E10-D10,2))`
- `MIN($B$2,G10)` and `IF(AND($B$3="Yes",MONTH(A10)=12),0,...)` as named in the hooks.
- Month key `=DATE(YEAR(A5),MONTH(A5),1)` and Used `=SUMIF(Log!$D$5:$D$1004,A10,Log!$B$5:$B$1004)` (the topics file's `SUMIF(Log!D:D,...)` is a fixed range in the template).
- Balancing CHECK in words: included + opening carry - (used - overage) - expired - final carry = 0.00.

## Sample data (fictional bookkeeping client)
Log rows 5 to 14 (in this order; the last row is out of date order on purpose, "any order"):
| Date | Hours | Task |
|---|---|---|
| 07/08/2026 | 4.00 | July close: bank and card reconciliations |
| 07/22/2026 | 2.50 | Payroll setup questions |
| 08/03/2026 | 6.00 | Catch-up on vendor bills |
| 08/17/2026 | 8.00 | Mid-year cleanup of categories |
| 09/09/2026 | 2.00 | August close |
| 10/01/2026 | 5.25 | September close and sales report |
| 10/30/2026 | 7.00 | New point-of-sale export mapping |
| 11/12/2026 | 9.50 | October close and inventory count help |
| 12/31/2026 4:30 PM | 1.50 | Year-end call (4:30 PM) |
| 12/09/2026 | 2.50 | November close |

Months result (recalculated in LibreOffice Calc 24.2.7.2):
| Month | Included | Carried in | Available | Used | Overage | Unused | Carry out | Expired | Overage to bill | Note |
|---|---|---|---|---|---|---|---|---|---|---|
| Jul 2026 | 10.00 | 0.00 | 10.00 | 6.50 | 0.00 | 3.50 | 3.50 | 0.00 | $0.00 | Unused hours roll over |
| Aug 2026 | 10.00 | 3.50 | 13.50 | 14.00 | 0.50 | 0.00 | 0.00 | 0.00 | $42.50 | Overage |
| Sep 2026 | 10.00 | 0.00 | 10.00 | 2.00 | 0.00 | 8.00 | 5.00 | 3.00 | $0.00 | Above the cap: some hours expire |
| Oct 2026 | 10.00 | 5.00 | 15.00 | 12.25 | 0.00 | 2.75 | 2.75 | 0.00 | $0.00 | Unused hours roll over |
| Nov 2026 | 10.00 | 2.75 | 12.75 | 9.50 | 0.00 | 3.25 | 3.25 | 0.00 | $0.00 | Unused hours roll over |
| Dec 2026 | 10.00 | 3.25 | 13.25 | 4.00 | 0.00 | 9.25 | 0.00 | 9.25 | $0.00 | Year-end reset: unused hours expire |

Totals: included 60.00, opening carry 0.00, used 48.25, overage 0.50 hours, overage to bill $42.50 (0.50 x $85.00), expired 12.25 (3.00 in September + 9.25 in December), carry after the last month 0.00, hours balance 0.00, CHECK OK. Log: 10 rows OK, 48.25 hours, 0 Check rows, earliest month Jul 2026, latest Dec 2026. December used 4.00 = 2.50 (12/09) + 1.50 (12/31/2026 4:30 PM).

Other numbers the post may quote (LibreOffice, scratch copies of the sample):
- Reset No, 7 months (to 01/2027): December 9.25 unused, 5.00 carries into January, 4.25 expire; January available 15.00. With reset Yes, January carries in 0.00 and available is 10.00.
- First month 12/2026, reset Yes: December resets in the first row (cap does not matter there).

## Traps (LibreOffice Calc 24.2.7.2 only, scratch copies of the sample)
1. Month window that stops at the month-end date: Used as `=SUMIFS(hours,date,">="&A15,date,"<="&EOMONTH(A15,0))` gave December 2.50 instead of 4.00, because the 12/31/2026 4:30 PM entry is later than 12/31/2026 (midnight). December unused and expired 10.75 instead of 9.25; total used 46.75. The month key (DATE of YEAR and MONTH) puts it in December.
2. Carry without the cap (`=G` instead of `MIN($B$2,G)`): September carried 8.00 instead of 5.00; October available 18.00 instead of 15.00; December expired 12.25 instead of 9.25.
3. Carry without the year-end IF: December carried 5.00 into the next year, 4.25 expired instead of 9.25.
4. In all three traps the hours balance stayed 0.00 and CHECK said OK. The balance proves every hour is accounted for (used, expired or carried); it does not prove the carry rule is the one in your agreement. Do not write that CHECK catches a wrong formula.
5. Hours typed as a time: 1:15 typed in the Hours column is a time of day (0.052 of a day). Before the fix it counted as 0.05 hours (December used 4.05). The template now shows "Check: over 2 decimals" for it and leaves it out. A time that happens to be a 2-decimal number (3:36 = 0.15) is not caught. Post advice: type 1.25, not 1:15.
6. Text hours ("2.5") show "Check: hours are text" and are not counted; Months N21 counts them and CHECK says Check.
7. Without ROUND in E, F, G and I, LibreOffice gave the same results on all 45 edge cases (ten 0.1-hour entries = 1.00, "All hours used"). Do not claim a floating-point problem in any app; ROUND is insurance.
8. B3 "yes" in lower case works in LibreOffice (text compare ignores case); "Y" or blank shows Settings Check.

## "To confirm" replacements for the hooks
- Opening 1: carry out formula and unused formula confirmed as above (use row 10 references or say "for the first month row"). "September's 8.00 unused hours carry 5.00 into October and 3.00 expire" confirmed (LibreOffice recalculation, not probe only).
- Opening 2: "December had 13.25 hours available and 4.00 used, so 9.25 hours expire" confirmed.
- Opening 3: "August had 13.50 hours available and 14.00 used, so 0.50 hours are overage and nothing carries into September" confirmed; overage to bill at $85.00/hour is $42.50.
- Finding (f): the 12/31/2026 4:30 PM entry lands in December and the hours balance is 0.00: confirmed in the template recalculation.

## How to use tab (what it says)
1. Months B1:B7 are your own terms (list of the 7 settings, hours with up to 2 decimals; sample is a fictional bookkeeping client 07/2026 to 12/2026). 2. Log A5:C1004: one row per session, date (time fine), hours as a decimal with up to 2 decimals, task, any order; do not type 1:15 (read as 0.05 hours). 3. Month key and Used formulas. 4. Carried in = last month's carry out, first month takes B4; Available; carried and new hours are pooled, neither is used first. 5. Overage, overage to bill, unused; an overage month carries 0. 6. Carry out and expired formulas; December with B3 = Yes carries nothing. 7. Totals and the hours balance N20 (0.00 when every hour is accounted for). 8. CHECK N25 conditions; entries outside the months are not counted (Log F says No). 9. Log Check reasons, including more than 2 decimals (1:15 as a time, or 0.125). 10. One rule only; not modeled: rolled hours expiring after one month, using rolled hours first, a contract year not ending in December, a cap on the total balance. 11. Your own agreement's terms; no contract interpretation; overage is hours times your rate, no tax. Then "Checked in LibreOffice Calc only; not opened in Excel or Google Sheets." and "Google Sheets: File > Import > Upload this .xlsx."

## Print
US Letter: Months 1 page landscape, Log 24 pages landscape (formula rows run to 1004; header row 4 repeats), How to use 1 page portrait. 26 pages in the LibreOffice PDF export, no error text.
