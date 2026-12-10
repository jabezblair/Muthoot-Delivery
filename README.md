# Muthoot Delivery Tracker

A fresh, standalone Flask project for tracking valuable-consignment delivery from courier movement through Consigned CE handover, proof submission, and Manager verification.

## Run on Windows

1. Install Python 3.10 or newer.
2. Extract this project folder.
3. Double-click `run_windows.bat`. On the first run it creates a local virtual environment and installs the two required packages. Later runs start the application directly.
4. Open <http://127.0.0.1:5000>.

You can also start it manually from this folder:

```powershell
py -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
.venv\Scripts\python.exe app.py
```

The app creates its SQLite database and uploads folder the first time it starts. The database is stored under `instance/tracker.db`.

## Demo accounts

| Role | Username | Password |
|---|---|---|
| Manager | `manager` | `Manager@123` |
| Consigned CE | `ce001` | `CE@12345` |

The database seeds illustrative records on first startup. Do not use these accounts or sample records for real shipments. The development server listens only on this computer. Set a managed secret key, production database, secure file storage, and deployment server before any shared use.

## Included operations

- Manager and CE sign-in with role-specific access
- Manager dashboard with status counts, search, filters, and aged-record alerts
- Consignment creation, CE assignment, and self-claim of unassigned records
- Excel `.xlsx` / `.xlsm` import and Excel export
- Manual Professional Courier status updates
- CE courier-receipt acknowledgement and branch-handover status updates
- Proof-of-delivery upload and Manager approve/reject verification
- Delivery exception reattempts, in-app reminders, and reminder acknowledgement
- Consignment event history and CE performance summaries

## Important boundary

This academic prototype does not connect to a courier tracking API, SMS, email, WhatsApp, or other external service. Courier milestones and reminder actions are entered in the application. Use fictional/sample data only; the project is not hardened for operational valuable-consignment handling.

To reset the local demo data, stop the app and remove `instance/tracker.db`; it will be recreated on the next start. Uploaded proof files are stored under `uploads/`.
