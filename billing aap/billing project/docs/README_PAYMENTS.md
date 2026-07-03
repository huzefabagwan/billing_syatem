# Payments & WhatsApp (Pay Now) — Quick Notes

This small document explains environment variables (Twilio) used by the app and how to run the included unit tests for the Pay Now flow.

Environment variables (optional — if not provided, the app falls back to an outbox + WhatsApp Web):

- TWILIO_ACCOUNT_SID — your Twilio Account SID (string)
- TWILIO_AUTH_TOKEN — your Twilio Auth Token (string)
- TWILIO_WHATSAPP_FROM — WhatsApp-enabled Twilio 'From' address (e.g. `whatsapp:+1415xxxxxxx`)
- TWILIO_FROM — (optional) SMS sender phone number for SMS fallback (not required for WhatsApp)
- WA_CLOUD_TOKEN, WA_PHONE_NUMBER_ID — (optional) WhatsApp Cloud API credentials (the app will attempt this if configured)

Behavior:
- If Twilio WhatsApp credentials are present and requests is available, the app will attempt to send the confirmation via Twilio.
- Otherwise the app appends the message to `sms_outbox.json` for manual processing and opens WhatsApp Web (browser) with the message prefilled for manual send.

Unit tests:

The project includes a small pytest file under `tests/test_pay_now.py`.

To run the tests (PowerShell / Windows):

```powershell
cd "d:\Tech master\big project\my_project"
# (optional) create and activate a venv
# python -m venv .venv; .\.venv\Scripts\Activate.ps1
pip install pytest
pytest -q
```

What the tests cover:
- `test_send_payment_whatsapp_fallback_writes_outbox` — verifies that when Twilio env vars are NOT set the helper appends a record to `sms_outbox.json` and does not crash.
- `test_compute_account_totals_with_payments_and_transactions` — writes sample `transactions.json` and `payments.json` and ensures `compute_account_totals()` sums them correctly.

Notes:
- These are light, filesystem-based tests that avoid launching the Kivy UI. They exercise the backend persistence and message fallback behavior used by the Pay Now flow.
- If you want end-to-end UI tests for the Pay Now popup, we'll need a Kivy test harness or instrumentation (a bigger task).
