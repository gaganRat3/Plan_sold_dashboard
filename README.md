# Django Admin Plotly Dashboard (demo)

This demo shows how to add a custom dashboard page inside Django Admin at `/admin/dashboard/` using Plotly for interactive charts.

Quick start (Windows PowerShell):

1. Create a virtualenv and activate it:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

2. Install requirements:

```powershell
pip install -r requirements.txt
```

3. Run migrations and create a superuser:

```powershell
python manage.py migrate
python manage.py createsuperuser
```

4. Run the dev server and open the admin dashboard:

```powershell
python manage.py runserver
# visit http://127.0.0.1:8000/admin/dashboard/
```

Notes:
- If you have no `Sale` records, the dashboard view will fall back to generated sample data so you can see the chart immediately.
- Template `templates/admin/dashboard.html` extends `admin/base_site.html` so the page is inside the regular admin UI.
