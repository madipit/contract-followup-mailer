# Flow: send approved follow-up emails

**Trigger:** Recurrence, Monday to Friday at 09:03 (Romance Standard Time).

| Step | Action | Settings |
|---|---|---|
| 1 | Excel Online (Business) · **List rows present in a table** | File: the queue workbook in OneDrive; Table: `Envios` (format the sheet as a table first) |
| 2 | **Filter array** | `Aprobado` equals `Si` **and** `Enviado` is empty **and** `EnviarDesde` ≤ `formatDateTime(utcNow(),'yyyy-MM-dd')` |
| 3 | **Apply to each** (filtered rows) | |
| 3a | Outlook · **Send an email (V2)** | To = `Para`, Subject = `Asunto`, Body = `CuerpoHTML` (code view, so the HTML table renders) |
| 3b | Excel Online · **Update a row** | Key column `ID`; set `Enviado` = `utcNow()` |

## Safeguards

- **No double sends.** Only rows with an empty `Enviado` are processed, and the timestamp is written right after each email.
- **Human approval.** A row without `Aprobado = Si` is never sent.
- **Batching.** `EnviarDesde` spreads one requester's batches over consecutive business days.
- **Known risk.** If the workbook is open in the desktop app at 09:03, *Update a row* can fail after the email went out, and that row would be sent again the next day. Keep the file closed or opened only in Excel for the web.
