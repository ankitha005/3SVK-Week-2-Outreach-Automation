# 3SVK Week 2: Outreach, Webhook and SLA Engine

Builds on Week 1. `outreach_webhook_engine.gs` uses `withRetry` and `logPipelineRun` from `workflow.gs`.

[View the test Google Sheet](https://docs.google.com/spreadsheets/d/1VQttYz3_bmat4a_yYGfsN3xHpHlcF86G6lfqLmgtwcI/edit?usp=sharing)

## How to Run
1. Add both files to the Apps Script project of the Week 1 Sheet.
2. Run `setupWeek2()` (turns DRY_RUN on).
3. Run `setupWebhookToken()`.
4. Run `runWeek2Pipeline()`.
5. Run `installSlaTrigger()`.

## Flow
NEW -> QUEUED -> DISPATCHED -> REPLIED or ESCALATED. Only leads scoring 70+ are used.

## Sample Webhook Payloads
```json
{"token": "YOUR_TOKEN", "lead_id": "L-101", "event": "reply"}
{"token": "YOUR_TOKEN", "lead_id": "L-105", "event": "meeting_booked"}
{"token": "YOUR_TOKEN", "lead_id": "L-102", "event": "bounce"}
```

After deploying as a web app:
```bash
curl -L "YOUR_WEB_APP_URL" -H "Content-Type: application/json" -d '{"token":"YOUR_TOKEN","lead_id":"L-105","event":"meeting_booked"}'
```

## Test Results
- 9 leads queued and dispatched in dry run; reruns sent 0.
- Wrong token rejected, valid reply updated, repeat ignored, bounce escalated.
- Simulated 49-hour delay escalated L-104 once.
- Bad JSON rejected and `meeting_booked` updated the lead.

## Limitations
- `doPost` was tested inside Apps Script, not over the internet.
- No live emails were sent.
- Do not rerun `runTestPipeline()` after outreach starts, as statuses are stored by row.
- In dry run, DISPATCHED means a simulated send.
- A row left as SENDING needs a manual check; it is never resent automatically.
- A failed live SLA digest is not resent.
