# Monthly invoice automation

An automation for businesses that bill projects in installments. It creates each invoice in QuickBooks, has QuickBooks email it, files a PDF copy and updates a tracking sheet. Nothing goes out until someone ticks "Approved".

This is a working demo. It runs on a QuickBooks sandbox, and the consulting firm and its customers are all fictional.

## The problem

Say a consultant signs a $24,000 project: $8,000 down, then four monthly payments of $4,000. That's five invoices to remember. With three projects running, it's 18, and each one has to go to the right customer for the right amount. Miss one and you get paid late.

## How it works

1. The down payment is scheduled for when the project is approved. Installments follow on the first Monday of each month.
2. Every invoice gets a row in the sheet with its amount, milestone and scheduled date.
3. The owner ticks "Approved" on the ones that are ready.
4. Each morning between 8 and 9, the script looks for approved invoices whose date has arrived. It creates them in QuickBooks and saves a PDF to the customer's Google Drive folder.
5. QuickBooks emails the invoice, with the consultant on copy.
6. The sheet marks it "Sent" only after QuickBooks confirms the email went out.

![Invoice Log tab with approvals, dates and statuses](monthly-invoice-automation-images/invoice-log.png.png)

*The Invoice Log. Each row is one invoice, and nothing is sent until "Approved" is ticked.*

![Invoice created in the QuickBooks sandbox](monthly-invoice-automation-images/quickbooks-invoice.png)

*An invoice the script created in the QuickBooks sandbox.*

![Invoice email in the test inbox](monthly-invoice-automation-images/invoice-email.png)

*The email QuickBooks sends. In demo mode it lands in a test inbox.*

## What it checks first

- The customer has to match the customer list, and the project has to belong to that customer.
- The amount must be above zero and the scheduled date must be a real date.
- An invoice number that appears on two rows blocks both of them.
- Each project's installments are added up and compared with the contract total. A mismatch shows "Check".

A row that fails is held, and the reason is written in its Notes column. There's also a "Check rows" menu item that lists what would stop each unsent row, without sending anything.

![WRN-03 held because the customer name was not found](monthly-invoice-automation-images/customer-not-found.png)

*The customer name on WRN-03 is missing its last letter. I left it that way to show the check working: the script couldn't match the name, so it held the invoice and said why.*

![Projects tab with one total marked Check](monthly-invoice-automation-images/project-check.png)

*The same typo shows up on the Projects tab. Wrenfield has $16,000 scheduled against an $18,000 contract, so it's marked "Check".*

## When something goes wrong

If the email fails, the invoice number is already saved in the sheet. The next run retries the email with that same invoice, so the customer never gets billed twice. Problems on a scheduled run also trigger an alert email to the owner.

Demo mode can only send to the test address. Live mode sends to the customer, and it refuses placeholder addresses.

## What I changed after the first version

The first version emailed invoices from Gmail. It worked, but QuickBooks had no idea, so it listed invoices as "Not sent" while the sheet said "Sent". Now QuickBooks does the sending and the sheet records what QuickBooks confirms.

The sample invoices in the sheet (1038 to 1050) went out before that change. I left them alone instead of sending them again.

## Testing

I ran the script through simulated cases first, including failed emails, wrong customers and duplicate invoice numbers. Then I sent real test invoices through the QuickBooks sandbox in demo mode, plus one in live mode to an inbox I own. No real client has been emailed.

Some invoiced dates in the sheet are earlier than the scheduled ones. I ran those ahead of time to try the full process without waiting months.

## Limits

QuickBooks can only put the customer's name and the invoice number in its email. The project and installment are on the attached invoice instead.

The script only connects to a QuickBooks sandbox, even in live mode. Using it with a real company means changing the QuickBooks address in the code and connecting with production keys.

## Why not just use recurring invoices?

For one customer on a fixed monthly amount, QuickBooks' own recurring invoices are the better choice. This is for businesses running several projects at once, where someone wants to approve every invoice in one place and catch mistakes before they go out.

## Built with

Google Sheets, Google Apps Script, QuickBooks Online (sandbox), Google Drive, Gmail

## The code

The full script is in [Code.gs](Code.gs). It runs inside the Google Sheet and uses the OAuth2 library for Apps Script to connect to QuickBooks. The QuickBooks keys are kept in Script Properties, so they aren't in the code.

## Related

I also built an [unpaid invoice follow-up](https://github.com/kathleen-automates/unpaid-invoice-follow-up) that works with this one. It sends reminders at 3, 14 and 30 days overdue, and the final notice waits for approval.

## Contact

Built by Kathleen. Find me on [LinkedIn](https://www.linkedin.com/in/kathleen-dedios).
