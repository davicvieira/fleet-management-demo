# FleetOps — Fleet & Maintenance Management

**Portfolio demo · v1.2**

FleetOps is a lightweight web application designed around everyday fleet maintenance workflows. It prioritizes actionable information, clear deadlines and straightforward record keeping over decorative dashboards.

## Dashboard Preview

![FleetOps Dashboard](screenshots/01-dashboard.png)


## Features

- Fleet overview with 48 fictional vehicles and status-based filters.
- Individual vehicle records, inspection deadlines and maintenance history.
- Preventive inspection monitoring and service scheduling.
- Workshop work orders, unique order numbers, release forecasts and completion tracking.
- Excel export of fleet, maintenance and appointment records.
- Automatically initialized SQLite database with sample data.

## Run locally

Requires Python 3.10 or newer.

```bash
python -m pip install -r requirements.txt
python app.py
```

Open http://127.0.0.1:8080 in your browser. The database is created automatically on first launch.

## Example workflow

1. Filter the fleet by overdue inspections.
2. Open a vehicle record and schedule a service.
3. Record a completed checklist with a unique work order number.
4. Return to the dashboard to see the recalculated status.

Scheduling alone does not reset the inspection deadline.

## Technology

Python, Flask, Jinja, SQLite, HTML, CSS and openpyxl.

## Scope and limitations

This is a local portfolio demonstration, not a production-ready service. All seeded records are fictional. It does not include user authentication or role-based access control. Do not expose it directly to the internet or use it to store confidential information. A production deployment requires additional security, validation, backups and operational testing.

## Author

Davi Vieira — Business systems development and process automation, with a background in logistics and operations.


## Application Screenshots

### Fleet Overview
Vehicle management, operational status and filtering.

![Fleet Overview](screenshots/02-fleet.png)

### Vehicle Details
Individual vehicle records and maintenance deadlines.

![Vehicle Details](screenshots/03-vehicle-details.png)

### Workshop Management
Work orders, vehicle downtime and release forecasts.

![Workshop](screenshots/04-workshop.png)

### Preventive Maintenance
Inspection cycles, deadlines and overdue alerts.

![Preventive Maintenance](screenshots/05-preventive.png)

### Maintenance Scheduling
Service planning and upcoming appointments.

![Schedule](screenshots/06-schedule.png)
