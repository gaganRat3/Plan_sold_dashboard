from django.db import models


class Sale(models.Model):
    date = models.DateField()
    product = models.CharField(max_length=100, verbose_name='Website Name')
    # Fields to capture frontend form data
    staff_name = models.CharField(max_length=100, blank=True, verbose_name='Staff Name')
    plan = models.CharField(max_length=50, blank=True, verbose_name='Plan')
    price = models.DecimalField(max_digits=10, decimal_places=2, default=0, verbose_name='Price')
    plan_status = models.CharField(max_length=20, blank=True, verbose_name='Plan Status')

    class Meta:
        ordering = ['date']

    def __str__(self):
        # `amount` removed; show price instead for a human-readable representation
        return f"{self.date} - {self.product} ({self.plan}) - {self.price}"
