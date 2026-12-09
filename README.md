# Ops data automation

I'm a Stock and Data Integrity Manager at a regulated UK medical device manufacturer. I look after inventory accuracy across several sites and an outsourced (3PL) warehouse, and supply chain master data in Epicor Kinetic.

This page describes the automation I built for that work.

## The problem

The business runs on Epicor Kinetic. Finished goods are held at a 3PL warehouse that runs its own system. Most of the daily work sat in the gap between the two: exporting from the ERP, checking it against the 3PL's stock report, and retyping the result into the 3PL's spreadsheets.

## Python tools

Each tool is a small desktop window written for non-technical colleagues. They run by double-clicking, with no setup. The logic is kept separate from the interface and covered by automated tests (pytest).

| Tool | What it does | Time per request |
|---|---|---|
| Movement requests | Checks an ERP order against the 3PL's stock, fills in the 3PL's request template and works out case counts from the 3PL's pack configuration. | 43.5 min to 1 min |
| Warehouse orders | Checks each order line against 3PL stock, adds case counts and required dates, and flags short lines. | 25 min to 30 sec |
| Pack-out | Matches packing lists that come back with no order reference to the right order lines, treating it as a quantity allocation rather than a line-by-line match. | 1 hr 45 min to 2 min |
| Stock reconciliation | Matches the ERP and the 3PL (or a stock take) by part and lot, repairs codes Excel has damaged, and suggests a reason for every difference. | Estimated 3 days saved per run |
| Single SKU reconciliation | Rebuilds both systems' history for one part and shows when they last agreed and which movements don't pair up. | Logged per run |

Together the first three save about 1,985 hours a year at minimum volumes.

## Handover and maintenance

The tools don't depend on me to run. Each Python tool sits on the team's shared drive with its own SOP, and the KPI reports from the reconciliation tools are saved there too. The report filing flow is set up on a second coordinator's PC as well as mine.

Each tool also has a maintenance note for whoever fixes it: what it depends on, what usually breaks it and how to check it after a change. The most common failure for all of them is a change to an input file's layout, from the ERP or the 3PL. The planned move from Epicor to SAP will replace every ERP export, so each tool's input mapping will need rewriting and retesting before go-live.

Problems the tools handle that the manual process kept getting wrong:

- **Leading zeros.** One system drops them and the other keeps them. Matching ignores them, but won't guess if two different codes would collapse into one.
- **Stale stock data.** Every shortage shows the time of the stock report it came from, so nobody chases stock that has since arrived.
- **Case counts.** These come from the 3PL's pack configuration, never from dividing order quantities. If there's no readable configuration, the tool says so instead of guessing.

## Where AI is and isn't used

I build with AI assistants. The process design, requirements, testing against real data and corrections are mine.

The tools themselves run without AI. They're used dozens of times a week on stock, batch and cost data, and the results go into audited records. Plain code is free to run, keeps company data off outside services, and gives the same answer every time.

The one exception is an optional step, off by default, that drafts plain-English explanations of reconciliation differences. Only lines that differ are sent, part and lot numbers are masked first, every figure in the reply is checked against the source facts, and token use is logged so the cost is measured. It is scored against a set of hand-written test cases.

## Other work

- **Power BI:** a year-end stock take report that tracks every count difference from count to correction and checks posted corrections against the ERP.
- **Excel control:** an adjustment approval form that flags write-offs already covered by the finance provision before anyone signs.
- **Power Automate:** a desktop flow that files 15 recurring 3PL reports from a shared inbox (run on two PCs), and a Microsoft Form, SharePoint list and cloud flows that replaced email requests to the master data team with one tracked queue.
- **Power Automate:** a discrepancy log for differences between the ERP and the 3PL. Each case is a row in a SharePoint list. One cloud flow, run from the row, asks the 3PL for a batch trace and marks the case as waiting. A second flow picks up the reply from the shared inbox, finds the case from an ID in the subject line, attaches the file to it and moves it to investigating. Every case and its evidence now sit in one place, not across an inbox.

## Skills used

Python (pandas, openpyxl, tkinter, pytest), Power Automate (cloud and desktop), Power BI, Excel, SharePoint, Microsoft Forms, Epicor Kinetic.
