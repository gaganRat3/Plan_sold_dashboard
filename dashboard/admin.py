from django.contrib import admin
from django.contrib.admin import AdminSite, ModelAdmin
from django.urls import path
from django.utils.translation import gettext_lazy as _

from decimal import Decimal

from .models import Sale
from .views import dashboard_view


class CustomAdminSite(AdminSite):
    site_header = 'My Admin Dashboard'
    site_title = 'Admin'
    index_title = 'Site administration'

    def get_urls(self):
        urls = super().get_urls()
        custom_urls = [
            path('dashboard/', self.admin_view(dashboard_view), name='dashboard'),
        ]
        # place our dashboard URL before the default ones
        return custom_urls + urls


custom_admin_site = CustomAdminSite(name='custom_admin')


@admin.register(Sale, site=custom_admin_site)
class SaleAdmin(ModelAdmin):
    # Show the same fields as the frontend form. Do not change frontend behavior.
    # `amount` field was removed from the model; compute it from price
    list_display = ('date', 'product', 'plan', 'price', 'staff_name', 'plan_status', 'computed_amount')
    list_filter = ('plan', 'plan_status')
    search_fields = ('product', 'staff_name')
    # Make product (Website Name) clickable to edit
    list_display_links = ('product',)

    def computed_amount(self, obj):
        """Compute amount = price for display in admin.

        Returns a string formatted to two decimals, or None if unavailable.
        """
        try:
            base = Decimal(obj.price or 0)
            amount = base.quantize(Decimal('0.01'))
            if amount < 0:
                amount = Decimal(0)
            return f"{amount:.2f}"
        except Exception:
            return None

    computed_amount.short_description = 'Amount'
