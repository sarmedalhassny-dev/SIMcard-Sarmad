# Zain SIM Tracker (Web)

Modern web dashboard for SIM inventory, renewals, and alerts.

## Features
- Inventory management (add/update/delete)
- Renewal tracking
- Alerts for duplicate renewals in the same month
- Excel import/export
- Fast search and status filters

## Local Run
```powershell
cd "C:\Users\msi\Desktop\sim tricker"
dotnet run --project .\ZainSimTracker.Web --urls http://localhost:5055
```
Open: `http://localhost:5055`

## Database
SQLite is created automatically at:
`ZainSimTracker.Web\App_Data\zain_sim.db`

## Excel Columns
Inventory sheet:
- MSISDN
- OwnerName
- WorkLocation
- ServiceType
- SubscriptionValue
- SubscriptionDuration
- Status
- Notes
- DateAdded

Renewals sheet:
- MSISDN
- ServiceType
- SubscriptionValue
- SubscriptionDuration
- RenewalDate

## Build
```powershell
dotnet build .\ZainSimTracker.Web
```
