from django.urls import path


from dashboard.admin import custom_admin_site
from dashboard.views import homepage_view, dashboard_history_view
from dashboard.views import edit_sale_view, delete_sale_view
from dashboard.views import standalone_dashboard_view, staff_month_json_view
from dashboard.views import export_sales_csv_view, export_sales_xlsx_view, upload_sales_view

urlpatterns = [
    path('', homepage_view, name='homepage'),
    path('dashboard/', standalone_dashboard_view, name='custom_dashboard'),
    path('admin/', custom_admin_site.urls),
    path('history/', dashboard_history_view, name='dashboard_history'),
    path('history/staff_month_json/', staff_month_json_view, name='staff_month_json'),
    path('history/export/csv/', export_sales_csv_view, name='dashboard_history_export_csv'),
    path('history/export/xlsx/', export_sales_xlsx_view, name='dashboard_history_export_xlsx'),
    path('history/import/', upload_sales_view, name='dashboard_history_import'),
    path('sale/<int:sale_id>/edit/', edit_sale_view, name='edit_sale'),
    path('sale/<int:sale_id>/delete/', delete_sale_view, name='delete_sale'),
]
