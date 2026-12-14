# Contract follow-up mailer

Chasing missing signed documents on approved contracts, without writing a single email by hand. **Python** builds a reviewed email queue in Excel and a **Power Automate** flow sends it in daily batches.

> Portfolio version of a process I built and ran at a wholesale telecom company. Names, systems, links and data have been replaced. The sample data is synthetic.

## The problem

About 150 approved contracts from a previous year were missing signed documents. Each case needed something different from a different requester: upload the contract, add the client's or the company's signature, or tick a check. Writing those emails by hand, and keeping track of who had already been asked, wasn't viable.

## How it works

```mermaid
flowchart LR
  A[CRM / approvals export<br>CSV] --> B[build_queue.py<br>classify + group + batch]
  B --> C[Excel queue<br>Envios sheet]
  C --> D{Human review<br>Aprobado = Si}
  D --> E[Power Automate<br>Mon–Fri 09:03]
  E --> F[Email per requester<br>HTML table + links]
  E --> G[Writes timestamp<br>in Enviado]
```

1. **Classify** each case by what is missing: no document, client signature only, company signature only, no signatures, complete, or a document type that has no checks by design.
2. **Route.** Cases that only need the operator (complete documents) go to a separate `Gestor` sheet. The rest are grouped by requester.
3. **Batch.** Each requester gets N cases per email, one batch per business day, so nobody receives 20 cases at once.
4. **Review.** Nothing is sent until a person sets `Aprobado = "Si"` on the row.
5. **Send.** The flow emails approved rows that have no timestamp yet, then writes `utcNow()`. Rows already sent are never sent again.

## Results

- 148 cases chased without writing emails by hand.
- 569 signature sheets reviewed and 208 signed contracts loaded during the regularisation.
- Requesters got one short, actionable email a day, with direct links, instead of one long list.

## Run it

```bash
pip install openpyxl
python build_queue.py sample-data/pending_contracts_sample.csv cola_envios.xlsx --por-correo 2 --inicio 2026-12-14
```

Input columns: `case_id, contract_name, requester_name, requester_email, doc_id, doc_type, signed_by_client, signed_by_company, doc_url, case_url`.

The flow definition is in [`power-automate/FLOW.md`](power-automate/FLOW.md).

## Stack

Python (csv, openpyxl) · Power Automate (Recurrence, Excel Online, Outlook) · OneDrive

---
Built by Marcel Dias with Claude as a development copilot. I'm not a programmer: I automate business processes.
