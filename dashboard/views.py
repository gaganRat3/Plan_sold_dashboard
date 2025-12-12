import logging
import json
from collections import defaultdict
from datetime import datetime, date, timedelta
from decimal import Decimal, InvalidOperation


from django.db import connection
from django.shortcuts import render, redirect
from django.urls import reverse
from django.http import Http404, HttpResponse
from django.core.paginator import Paginator, EmptyPage, PageNotAnInteger
from django.contrib import messages
from django.contrib.auth.decorators import user_passes_test, login_required

try:
    import plotly
    import plotly.graph_objs as go
    PLOTLY_AVAILABLE = True
except Exception:
    PLOTLY_AVAILABLE = False

from .models import Sale
import csv
import io
try:
    from openpyxl import Workbook
    OPENPYXL_AVAILABLE = True
except Exception:
    OPENPYXL_AVAILABLE = False


def _compute_amount_decimal(price):
    try:
        base = Decimal(str(price or 0))
        amt = base.quantize(Decimal('0.01'))
        if amt < 0:
            return Decimal('0.00')
        return amt
    except (InvalidOperation, TypeError, ValueError):
        return None


def _get_sale_row_by_id(sid):
    q = "SELECT id, date, product, staff_name, plan, price, plan_status FROM dashboard_sale WHERE id = %s"
    with connection.cursor() as cursor:
        cursor.execute(q, [sid])
        row = cursor.fetchone()
        if not row:
            return None
        (sid, sdate, product, staff_name, plan, price_raw, plan_status) = row
        amt = _compute_amount_decimal(price_raw)
        return {
            'id': sid,
            'date': sdate,
            'product': product,
            'staff_name': staff_name,
            'plan': plan,
            'price': price_raw,
            'plan_status': plan_status,
            'amount': amt,
        }


def edit_sale_view(request, sale_id):
    sale = _get_sale_row_by_id(sale_id)
    if sale is None:
        raise Http404('Sale not found')

    if request.method == 'POST':
        staff_name = request.POST.get('staff_name', sale['staff_name'])
        website_name = request.POST.get('website_name', sale['product'])
        plan = request.POST.get('plan', sale['plan'])
        price_str = request.POST.get('price', '')
        # discount removed from model and form
        plan_status = request.POST.get('plan_status', sale['plan_status'])
        date_str = request.POST.get('date')
        try:
            sale_date = datetime.strptime(date_str, '%Y-%m-%d').date() if date_str else sale['date']
        except Exception:
            sale_date = sale['date']

        base = None
        if price_str:
            try:
                base = float(price_str)
            except Exception:
                base = None

        if base is None:
            try:
                base = float(sale.get('price') or 0)
            except Exception:
                base = None

        if base is None:
            prices = {'Gold': 1200.0, 'Silver': 800.0, 'Diamond': 2500.0}
            base = prices.get(plan, 500.0)

        with connection.cursor() as cursor:
            cursor.execute(
                """
                UPDATE dashboard_sale
                SET product=%s, staff_name=%s, plan=%s, price=%s, plan_status=%s, date=%s
                WHERE id=%s
                """,
                [website_name, staff_name, plan, base or 0, plan_status, sale_date, sale_id]
            )
        messages.success(request, 'Sale record updated successfully.')
        return redirect('dashboard_history')

    return render(request, 'edit_sale.html', {'sale': sale})


def delete_sale_view(request, sale_id):
    sale = _get_sale_row_by_id(sale_id)
    if sale is None:
        raise Http404('Sale not found')

    if request.method == 'POST':
        with connection.cursor() as cursor:
            cursor.execute('DELETE FROM dashboard_sale WHERE id = %s', [sale_id])
        messages.success(request, 'Sale record deleted successfully.')
        return redirect('dashboard_history')

    return render(request, 'delete_sale.html', {'sale': sale})


from django.contrib.auth.decorators import user_passes_test, login_required

@login_required(login_url='/admin/login/')
@user_passes_test(lambda u: u.is_active and u.is_staff)
def dashboard_history_view(request):
    # Load rows safely via SQL and apply filters, then build staff-vs-month aggregation
    def get_all_sales_safe():
        q = "SELECT id, date, product, staff_name, plan, price, plan_status FROM dashboard_sale ORDER BY date DESC"
        rows = []
        with connection.cursor() as cursor:
            cursor.execute(q)
            for r in cursor.fetchall():
                (sid, sdate, product, staff_name, plan, price_raw, plan_status) = r
                amt = _compute_amount_decimal(price_raw)
                rows.append({
                    'id': sid,
                    'date': sdate,
                    'product': product,
                    'staff_name': staff_name,
                    'plan': plan,
                    'price': price_raw,
                    # discount removed
                    'plan_status': plan_status,
                    'amount': amt,
                })
        return rows

    all_sales = get_all_sales_safe()

    staff_name = request.GET.get('staff_name', '').strip()
    plan = request.GET.get('plan', '').strip()
    date_from = request.GET.get('date_from', '').strip()
    date_to = request.GET.get('date_to', '').strip()

    filtered = all_sales
    if staff_name:
        filtered = [s for s in filtered if s['staff_name'] and staff_name.lower() in s['staff_name'].lower()]
    if plan and plan != 'All plans':
        filtered = [s for s in filtered if s['plan'] and s['plan'].lower() == plan.lower()]
    if date_from:
        try:
            df = datetime.strptime(date_from, '%Y-%m-%d').date()
            filtered = [s for s in filtered if s['date'] and s['date'] >= df]
        except Exception:
            pass
    if date_to:
        try:
            dt = datetime.strptime(date_to, '%Y-%m-%d').date()
            filtered = [s for s in filtered if s['date'] and s['date'] <= dt]
        except Exception:
            pass

    with connection.cursor() as cursor:
        cursor.execute('SELECT COUNT(*) FROM dashboard_sale')
        total_records = cursor.fetchone()[0]

    staff_month = defaultdict(lambda: defaultdict(float))
    # Group sales by month and staff for grouped bar chart
    from collections import defaultdict
    staff_month_amounts = defaultdict(lambda: defaultdict(float))
    months_set = set()
    staff_set = set()
    for s in filtered:
        try:
            d = s.get('date')
            month = d.strftime('%Y-%m') if d else None
            staff = s.get('staff_name') or 'Unknown'
            amt = float(s.get('amount') or 0.0)
            if month:
                months_set.add(month)
                staff_set.add(staff)
                staff_month_amounts[staff][month] += amt
        except Exception:
            continue

    months = sorted(months_set)
    staff_list = sorted(staff_set)
    traces = []
    for staff in staff_list:
        y = [staff_month_amounts[staff].get(m, 0.0) for m in months]
        traces.append(go.Bar(name=staff, x=months, y=y))

    import plotly
    import plotly.graph_objs as go
    fig_staff = go.Figure(data=traces, layout=go.Layout(
        title='Staff vs Month',
        xaxis={'title': 'Month'},
        yaxis={'title': 'Sales (USD)'},
        barmode='group'
    ))
    staff_month_plot_json = json.dumps(fig_staff, cls=plotly.utils.PlotlyJSONEncoder)

    # Additional charts
    # Revenue over time (months -> total revenue)
    revenue_by_month = {m: 0.0 for m in months}
    for s in filtered:
        try:
            d = s.get('date')
            month = d.strftime('%Y-%m') if d else None
            amt = float(s.get('amount') or 0.0)
            if month:
                revenue_by_month[month] += amt
        except Exception:
            continue
    revenue_months = months
    revenue_values = [round(revenue_by_month.get(m, 0.0), 2) for m in revenue_months]
    revenue_plot_json = json.dumps({'months': revenue_months, 'values': revenue_values})

    # Plan popularity over time (per-plan counts per month)
    # Dynamically detect plan names present in the filtered data so we handle any plan values.
    plan_set = set()
    for s in filtered:
        try:
            plan_val = (s.get('plan') or 'Unknown')
            plan_set.add(plan_val)
        except Exception:
            continue

    plan_names = sorted(list(plan_set)) if plan_set else ['Unknown']
    plan_month_counts = {p: {m: 0 for m in months} for p in plan_names}
    for s in filtered:
        try:
            d = s.get('date')
            month = d.strftime('%Y-%m') if d else None
            plan = (s.get('plan') or 'Unknown')
            if month:
                # ensure plan is present in counts (in case a new plan appeared after initialization)
                if plan not in plan_month_counts:
                    plan_month_counts[plan] = {m: 0 for m in months}
                plan_month_counts[plan][month] = plan_month_counts[plan].get(month, 0) + 1
        except Exception:
            continue

    plan_traces = []
    for p in plan_names:
        y = [plan_month_counts.get(p, {}).get(m, 0) for m in months]
        plan_traces.append({'name': p, 'y': y})

    plan_popularity_plot_json = json.dumps({'months': months, 'traces': plan_traces})

    # Sales by product (pie) - use revenue sums per product
    product_totals = {}
    for s in filtered:
        try:
            prod = s.get('product') or 'Unknown'
            amt = float(s.get('amount') or 0.0)
            product_totals[prod] = product_totals.get(prod, 0.0) + amt
        except Exception:
            continue
    product_labels = list(product_totals.keys())
    product_values = [round(product_totals[k], 2) for k in product_labels]
    product_pie_plot_json = json.dumps({'labels': product_labels, 'values': product_values})

    # Top performing staff (horizontal bar) - revenue per staff
    staff_totals = {}
    for s in filtered:
        try:
            staff = s.get('staff_name') or 'Unknown'
            amt = float(s.get('amount') or 0.0)
            staff_totals[staff] = staff_totals.get(staff, 0.0) + amt
        except Exception:
            continue
    # sort top 10
    top_staff = sorted(staff_totals.items(), key=lambda x: x[1], reverse=True)[:10]
    staff_names = [t[0] for t in top_staff]
    staff_values = [round(t[1], 2) for t in top_staff]
    top_staff_plot_json = json.dumps({'names': staff_names, 'values': staff_values})

    # Pagination: show 25 rows per page by default, allow ?page= and ?per_page=
    per_page = int(request.GET.get('per_page', 25))
    paginator = Paginator(filtered, per_page)
    page = request.GET.get('page', 1)
    try:
        sales_page = paginator.page(page)
    except PageNotAnInteger:
        sales_page = paginator.page(1)
    except EmptyPage:
        sales_page = paginator.page(paginator.num_pages)

    return render(request, 'dashboard_history.html', {
        'sales': sales_page.object_list,
        'page_obj': sales_page,
        'paginator': paginator,
        'total_records': total_records,
        'filtered_count': len(filtered),
        'filter_staff_name': staff_name or '',
        'filter_plan': plan or 'All plans',
        'filter_date_from': date_from or '',
        'filter_date_to': date_to or '',
        'staff_month_plot_json': staff_month_plot_json,
        'revenue_plot_json': revenue_plot_json,
        'plan_popularity_plot_json': plan_popularity_plot_json,
        'product_pie_plot_json': product_pie_plot_json,
        'top_staff_plot_json': top_staff_plot_json,
    })


def _sample_sales():
    today = date.today()
    data = []
    for i in range(6, 0, -1):
        d = today - timedelta(days=30 * i)
        data.append({'date': d.replace(day=1), 'amount': (i * 1000) + (i * 50), 'product': 'Demo Product'})
    return data


def dashboard_view(request):
    qs = Sale.objects.all()
    if qs.exists():
        rows = []
        for s in qs:
            try:
                amt = _compute_amount_decimal(s.price) or Decimal('0.00')
                rows.append({'date': s.date, 'amount': float(amt)})
            except Exception:
                rows.append({'date': s.date, 'amount': 0.0})
    else:
        rows = _sample_sales()

    agg = {}
    for r in rows:
        key = r['date'].strftime('%Y-%m')
        agg.setdefault(key, 0)
        agg[key] += float(r['amount'])

    months = sorted(agg.keys())
    values = [agg[m] for m in months]

    if PLOTLY_AVAILABLE:
        fig = go.Figure(
            data=[go.Bar(x=months, y=values, marker_color='rgb(55, 83, 109)')],
            layout=go.Layout(title='Sales by Month', xaxis={'title': 'Month'}, yaxis={'title': 'Sales (USD)'})
        )
        plot_json = json.dumps(fig, cls=plotly.utils.PlotlyJSONEncoder)
    else:
        plot_json = json.dumps({'months': months, 'values': values})

    total = sum(values) if values else 0
    last_month = values[-1] if values else 0

    context = {
        'plot_json': plot_json,
        'total_sales': total,
        'last_month_sales': last_month,
        'months': months,
        'values': values,
        'pairs': list(zip(months, values)),
    }

    return render(request, 'admin/custom_dashboard.html', context)


def standalone_dashboard_view(request):
    qs = Sale.objects.all()
    if qs.exists():
        rows = []
        for s in qs:
            try:
                amt = _compute_amount_decimal(s.price) or Decimal('0.00')
                rows.append({'date': s.date, 'amount': float(amt)})
            except Exception:
                rows.append({'date': s.date, 'amount': 0.0})
    else:
        rows = _sample_sales()

    agg = {}
    for r in rows:
        key = r['date'].strftime('%Y-%m')
        agg.setdefault(key, 0)
        agg[key] += float(r['amount'])

    months = sorted(agg.keys())
    values = [agg[m] for m in months]

    if PLOTLY_AVAILABLE:
        fig = go.Figure(
            data=[go.Bar(x=months, y=values, marker_color='rgb(55, 83, 109)')],
            layout=go.Layout(title='Sales by Month', xaxis={'title': 'Month'}, yaxis={'title': 'Sales (USD)'} )
        )
        plot_json = json.dumps(fig, cls=plotly.utils.PlotlyJSONEncoder)
    else:
        plot_json = json.dumps({'months': months, 'values': values})

    total = sum(values) if values else 0
    last_month = values[-1] if values else 0

    context = {
        'plot_json': plot_json,
        'total_sales': total,
        'last_month_sales': last_month,
        'months': months,
        'values': values,
        'pairs': list(zip(months, values)),
    }

    return render(request, 'custom_dashboard.html', context)


def homepage_view(request):
    if request.method == 'POST':
        website_name = request.POST.get('website_name', 'Website')
        date_str = request.POST.get('date')
        plan = request.POST.get('plan', '')
        staff_name = request.POST.get('staff_name', '')
        plan_status = request.POST.get('plan_status', '')

        try:
            sale_date = datetime.strptime(date_str, '%Y-%m-%d').date() if date_str else date.today()
        except Exception:
            sale_date = date.today()

        price_str = request.POST.get('price', '').strip()
        base = None
        if price_str:
            try:
                base = float(price_str)
            except Exception:
                base = None

        if base is None:
            prices = {'Gold': 1200.0, 'Silver': 800.0, 'Diamond': 2500.0}
            base = prices.get(plan, 500.0)
        Sale.objects.create(
            date=sale_date,
            product=website_name or 'Website',
            price=base or 0,
            staff_name=staff_name,
            plan=plan,
            plan_status=plan_status,
        )
        messages.success(request, 'Sale record added successfully.')
        return redirect(reverse('homepage'))

    return render(request, 'HomePage.html', {})
    return render(request, 'HomePage.html', {})
import logging
import json
from collections import defaultdict
from datetime import datetime, date, timedelta
from decimal import Decimal, InvalidOperation

from django.db import connection
from django.shortcuts import render, redirect, get_object_or_404
from django.urls import reverse
from django.http import Http404, JsonResponse
from django.contrib import messages

import plotly
import plotly.graph_objs as go

from .models import Sale


def _compute_amount_decimal(price):
    try:
        base = Decimal(str(price or 0))
        amt = base.quantize(Decimal('0.01'))
        if amt < 0:
            return Decimal('0.00')
        return amt
    except (InvalidOperation, TypeError, ValueError):
        return None


def edit_sale_view(request, sale_id):
    # Load sale via SQL to avoid problematic DB values
    def get_sale_safe(sid):
        q = "SELECT id, date, product, staff_name, plan, price, plan_status FROM dashboard_sale WHERE id = %s"
        with connection.cursor() as cursor:
            cursor.execute(q, [sid])
            row = cursor.fetchone()
            if not row:
                return None
            (sid, sdate, product, staff_name, plan, price_raw, plan_status) = row
            amt = _compute_amount_decimal(price_raw)
            return {
                'id': sid,
                'date': sdate,
                'product': product,
                'staff_name': staff_name,
                'plan': plan,
                'price': price_raw,
                'plan_status': plan_status,
                'amount': amt,
            }

    sale = get_sale_safe(sale_id)
    if sale is None:
        raise Http404('Sale not found')

    if request.method == 'POST':
        staff_name = request.POST.get('staff_name', sale['staff_name'])
        website_name = request.POST.get('website_name', sale['product'])
        plan = request.POST.get('plan', sale['plan'])
        price_str = request.POST.get('price', '')
        # discount removed from model
        plan_status = request.POST.get('plan_status', sale['plan_status'])
        date_str = request.POST.get('date')
        try:
            sale_date = datetime.strptime(date_str, '%Y-%m-%d').date() if date_str else sale['date']
        except Exception:
            sale_date = sale['date']

        # determine base price
        base = None
        if price_str:
            try:
                base = float(price_str)
            except Exception:
                base = None

        if base is None:
            try:
                base = float(sale.get('price') or 0)
            except Exception:
                base = None

        if base is None:
            prices = {'Gold': 1200.0, 'Silver': 800.0, 'Diamond': 2500.0}
            base = prices.get(plan, 500.0)

        # update row (amount is derived, not stored)
        with connection.cursor() as cursor:
            cursor.execute(
                """
                UPDATE dashboard_sale
                SET product=%s, staff_name=%s, plan=%s, price=%s, plan_status=%s, date=%s
                WHERE id=%s
                """,
                [website_name, staff_name, plan, base or 0, plan_status, sale_date, sale_id]
            )
        messages.success(request, 'Sale record updated successfully.')
        return redirect('dashboard_history')

    return render(request, 'edit_sale.html', {'sale': sale})


def delete_sale_view(request, sale_id):
    def get_sale_safe(sid):
        q = "SELECT id, date, product, staff_name, plan, price, plan_status FROM dashboard_sale WHERE id = %s"
        with connection.cursor() as cursor:
            cursor.execute(q, [sid])
            row = cursor.fetchone()
            if not row:
                return None
            (sid, sdate, product, staff_name, plan, price_raw, plan_status) = row
            amt = _compute_amount_decimal(price_raw)
            return {
                'id': sid,
                'date': sdate,
                'product': product,
                'staff_name': staff_name,
                'plan': plan,
                'price': price_raw,
                # discount removed
                'plan_status': plan_status,
                'amount': amt,
            }

    sale = get_sale_safe(sale_id)
    if sale is None:
        raise Http404('Sale not found')

    if request.method == 'POST':
        with connection.cursor() as cursor:
            cursor.execute('DELETE FROM dashboard_sale WHERE id = %s', [sale_id])
        messages.success(request, 'Sale record deleted successfully.')
        return redirect('dashboard_history')

    return render(request, 'delete_sale.html', {'sale': sale})


def dashboard_history_view(request):
    logger = logging.getLogger(__name__)

    # load rows safely via SQL
    def get_all_sales_safe():
        q = "SELECT id, date, product, staff_name, plan, price, plan_status FROM dashboard_sale ORDER BY date DESC"
        rows = []
        with connection.cursor() as cursor:
            cursor.execute(q)
            for r in cursor.fetchall():
                (sid, sdate, product, staff_name, plan, price_raw, plan_status) = r
                amt = _compute_amount_decimal(price_raw)
                rows.append({
                    'id': sid,
                    'date': sdate,
                    'product': product,
                    'staff_name': staff_name,
                    'plan': plan,
                    'price': price_raw,
                    'plan_status': plan_status,
                    'amount': amt,
                })
        return rows

    all_sales = get_all_sales_safe()

    # Apply filters from GET
    staff_name = request.GET.get('staff_name', '').strip()
    plan = request.GET.get('plan', '').strip()
    date_from = request.GET.get('date_from', '').strip()
    date_to = request.GET.get('date_to', '').strip()

    filtered = all_sales
    if staff_name:
        filtered = [s for s in filtered if s['staff_name'] and staff_name.lower() in s['staff_name'].lower()]
    if plan and plan != 'All plans':
        filtered = [s for s in filtered if s['plan'] and s['plan'].lower() == plan.lower()]
    if date_from:
        try:
            df = datetime.strptime(date_from, '%Y-%m-%d').date()
            filtered = [s for s in filtered if s['date'] and s['date'] >= df]
        except Exception:
            pass
    if date_to:
        try:
            dt = datetime.strptime(date_to, '%Y-%m-%d').date()
            filtered = [s for s in filtered if s['date'] and s['date'] <= dt]
        except Exception:
            pass

    # quick stats
    with connection.cursor() as cursor:
        cursor.execute('SELECT COUNT(*) FROM dashboard_sale')
        total_records = cursor.fetchone()[0]

    # compute staff vs month aggregation for chart (serialized JSON)
    # Group sales by month (YYYY-MM) and staff, sum amount for each staff in each month
    from collections import defaultdict
    staff_month_amounts = defaultdict(lambda: defaultdict(float))
    months_set = set()
    staff_set = set()
    for s in filtered:
        try:
            d = s.get('date')
            month = d.strftime('%Y-%m') if d else None
            staff = s.get('staff_name') or 'Unknown'
            amt = float(s.get('amount') or 0.0)
            if month:
                months_set.add(month)
                staff_set.add(staff)
                staff_month_amounts[staff][month] += amt
        except Exception:
            continue

    months = sorted(months_set)
    staff_list = sorted(staff_set)
    staff_traces = []
    for staff in staff_list:
        y = [staff_month_amounts[staff].get(m, 0.0) for m in months]
        staff_traces.append(go.Bar(name=staff, x=months, y=y))
    fig_staff = go.Figure(data=staff_traces, layout=go.Layout(
        title='Staff vs Month',
        xaxis={
            'title': 'Month',
            'type': 'category',
            'categoryorder': 'category ascending',
        },
        yaxis={'title': 'Sales (USD)'},
        barmode='group',
        autosize=True,
        margin=dict(l=40, r=40, t=60, b=40),
    ))
    plot_json_staff = json.dumps(fig_staff, cls=plotly.utils.PlotlyJSONEncoder)

    # Plan Popularity Over Time
    plan_set = set(s.get('plan', 'Unknown') for s in filtered)
    plan_names = sorted(list(plan_set))
    plan_month_counts = {p: {m: 0 for m in months} for p in plan_names}
    for s in filtered:
        try:
            d = s.get('date')
            # Use month name (e.g., 'Nov') for x-axis label
            month = d.strftime('%b') if d else None
            plan = s.get('plan', 'Unknown')
            if month:
                plan_month_counts[plan][month] = plan_month_counts[plan].get(month, 0) + 1
        except Exception:
            continue
    plan_traces = []
    # Use month names for x-axis
    month_names = []
    if filtered:
        # Get all unique months in order of appearance
        seen = set()
        for s in filtered:
            d = s.get('date')
            if d:
                m = d.strftime('%b')
                if m not in seen:
                    month_names.append(m)
                    seen.add(m)
    else:
        month_names = []
    for p in plan_names:
        y = [plan_month_counts.get(p, {}).get(m, 0) for m in month_names]
        plan_traces.append(go.Bar(name=p, x=month_names, y=y))
    fig_plan = go.Figure(data=plan_traces, layout=go.Layout(
        title='Plan Popularity Over Time',
        xaxis={'title': 'Month', 'type': 'category'},
        yaxis={
            'title': 'Count',
            'tickmode': 'linear',
            'dtick': 1,
            'tickformat': 'd',
            'rangemode': 'tozero',
        },
        barmode='group',
        autosize=True,
        margin=dict(l=40, r=40, t=60, b=40),
    ))
    plot_json_plan = json.dumps(fig_plan, cls=plotly.utils.PlotlyJSONEncoder)

    # Sales By Product (Pie)
    product_totals = {}
    for s in filtered:
        prod = s.get('product', 'Unknown')
        amt = float(s.get('amount') or 0.0)
        product_totals[prod] = product_totals.get(prod, 0.0) + amt
    product_labels = list(product_totals.keys())
    product_values = [round(product_totals[k], 2) for k in product_labels]
    fig_product = go.Figure(data=[go.Pie(labels=product_labels, values=product_values)], layout=go.Layout(title='Sales By Product'))
    plot_json_product = json.dumps(fig_product, cls=plotly.utils.PlotlyJSONEncoder)

    # Top Performing Staff (Horizontal Bar)
    staff_totals = {}
    for s in filtered:
        staff = s.get('staff_name', 'Unknown')
        amt = float(s.get('amount') or 0.0)
        staff_totals[staff] = staff_totals.get(staff, 0.0) + amt
    top_staff = sorted(staff_totals.items(), key=lambda x: x[1], reverse=True)[:10]
    staff_names = [t[0] for t in top_staff]
    staff_values = [round(t[1], 2) for t in top_staff]
    fig_top_staff = go.Figure(data=[go.Bar(y=staff_names, x=staff_values, orientation='h')], layout=go.Layout(title='Top Performing Staff', xaxis={'title': 'Sales (USD)'}, yaxis={'title': 'Staff'}))
    plot_json_top_staff = json.dumps(fig_top_staff, cls=plotly.utils.PlotlyJSONEncoder)

    # Debug print statements
    print("[DEBUG] dashboard_history_view - Total filtered rows:", len(filtered))
    print("[DEBUG] Plan names:", plan_names)
    print("[DEBUG] Product labels:", product_labels)
    print("[DEBUG] Staff totals:", staff_totals)

    # supply template context; chart data is included but chart is hidden until user presses the button
    # additional summary stats for the template (some templates reference these)
    try:
        total_sales_stat = Sale.objects.count()
    except Exception:
        total_sales_stat = total_records

    today = date.today()
    try:
        this_month_sales_stat = Sale.objects.filter(date__year=today.year, date__month=today.month).count()
    except Exception:
        this_month_sales_stat = 0

    try:
        plan_counts = {
            'Gold': Sale.objects.filter(plan__iexact='Gold').count(),
            'Silver': Sale.objects.filter(plan__iexact='Silver').count(),
            'Diamond': Sale.objects.filter(plan__iexact='Diamond').count(),
        }
    except Exception:
        plan_counts = {}
    # compute percentage strings for template bars (e.g. '42%')
    try:
        total_for_pct = total_sales_stat or total_records or 0
        if total_for_pct > 0:
            plan_percentage = {
                'Gold': f"{int(round(plan_counts.get('Gold', 0) / total_for_pct * 100))}%",
                'Silver': f"{int(round(plan_counts.get('Silver', 0) / total_for_pct * 100))}%",
                'Diamond': f"{int(round(plan_counts.get('Diamond', 0) / total_for_pct * 100))}%",
            }
        else:
            plan_percentage = {'Gold': '0%', 'Silver': '0%', 'Diamond': '0%'}
    except Exception:
        plan_percentage = {'Gold': '0%', 'Silver': '0%', 'Diamond': '0%'}

    return render(request, 'dashboard_history.html', {
        'sales': filtered,
        'total_records': total_records,
        'filtered_count': len(filtered),
        'filter_staff_name': staff_name or '',
        'filter_plan': plan or 'All plans',
        'filter_date_from': date_from or '',
        'filter_date_to': date_to or '',
        # Chart data for 4 main visualizations
        'plot_json_staff': plot_json_staff,
        'plot_json_plan': plot_json_plan,
        'plot_json_product': plot_json_product,
        'plot_json_top_staff': plot_json_top_staff,
        'months': months,
        'total_sales_stat': total_sales_stat,
        'this_month_sales_stat': this_month_sales_stat,
        'plan_counts': plan_counts,
        'plan_percentage': plan_percentage,
    })


def staff_month_json_view(request):
    """AJAX endpoint: return staff vs month aggregation as JSON.

    Accepts same filters as `dashboard_history_view` via GET parameters
    (staff_name, plan, date_from, date_to) so the client can request
    filtered data on-demand.
    """
    # Reuse logic similar to dashboard_history_view but only return JSON
    def get_all_sales_safe():
        q = "SELECT id, date, product, staff_name, plan, price, plan_status FROM dashboard_sale ORDER BY date DESC"
        rows = []
        with connection.cursor() as cursor:
            cursor.execute(q)
            for r in cursor.fetchall():
                (sid, sdate, product, staff_name, plan, price_raw, plan_status) = r
                amt = _compute_amount_decimal(price_raw)
                rows.append({
                    'id': sid,
                    'date': sdate,
                    'product': product,
                    'staff_name': staff_name,
                    'plan': plan,
                    'price': price_raw,
                    'plan_status': plan_status,
                    'amount': amt,
                })
        return rows

    all_sales = get_all_sales_safe()

    staff_name = request.GET.get('staff_name', '').strip()
    plan = request.GET.get('plan', '').strip()
    date_from = request.GET.get('date_from', '').strip()
    date_to = request.GET.get('date_to', '').strip()

    filtered = all_sales
    if staff_name:
        filtered = [s for s in filtered if s['staff_name'] and staff_name.lower() in s['staff_name'].lower()]
    if plan and plan != 'All plans':
        filtered = [s for s in filtered if s['plan'] and s['plan'].lower() == plan.lower()]
    if date_from:
        try:
            df = datetime.strptime(date_from, '%Y-%m-%d').date()
            filtered = [s for s in filtered if s['date'] and s['date'] >= df]
        except Exception:
            pass
    if date_to:
        try:
            dt = datetime.strptime(date_to, '%Y-%m-%d').date()
            filtered = [s for s in filtered if s['date'] and s['date'] <= dt]
        except Exception:
            pass

    staff_month = defaultdict(lambda: defaultdict(float))
    months_set = set()
    for s in filtered:
        try:
            d = s.get('date')
            month = d.strftime('%Y-%m') if d else None
            staff = s.get('staff_name') or 'Unknown'
            amt = float(s.get('amount') or 0.0)
            if month:
                months_set.add(month)
                staff_month[staff][month] += amt
        except Exception:
            continue

    months = sorted(months_set)
    traces = []
    for staff, mapping in staff_month.items():
        y = [mapping.get(m, 0.0) for m in months]
        traces.append({'name': staff, 'y': y})

    return JsonResponse({'months': months, 'traces': traces})


def export_sales_csv_view(request):
    """Export filtered sales as CSV. Respects same GET filters as history view."""
    # load rows
    q = "SELECT id, date, product, staff_name, plan, price, plan_status FROM dashboard_sale ORDER BY date DESC"
    rows = []
    with connection.cursor() as cursor:
        cursor.execute(q)
        for r in cursor.fetchall():
            (sid, sdate, product, staff_name, plan, price_raw, plan_status) = r
            amt = _compute_amount_decimal(price_raw)
            rows.append({
                'id': sid,
                'date': sdate,
                'product': product,
                'staff_name': staff_name,
                'plan': plan,
                'price': price_raw,
                'plan_status': plan_status,
                'amount': amt,
            })

    # apply filters
    staff_name = request.GET.get('staff_name', '').strip()
    plan = request.GET.get('plan', '').strip()
    date_from = request.GET.get('date_from', '').strip()
    date_to = request.GET.get('date_to', '').strip()

    filtered = rows
    if staff_name:
        filtered = [s for s in filtered if s['staff_name'] and staff_name.lower() in s['staff_name'].lower()]
    if plan and plan != 'All plans':
        filtered = [s for s in filtered if s['plan'] and s['plan'].lower() == plan.lower()]
    if date_from:
        try:
            df = datetime.strptime(date_from, '%Y-%m-%d').date()
            filtered = [s for s in filtered if s['date'] and s['date'] >= df]
        except Exception:
            pass
    if date_to:
        try:
            dt = datetime.strptime(date_to, '%Y-%m-%d').date()
            filtered = [s for s in filtered if s['date'] and s['date'] <= dt]
        except Exception:
            pass

    # prepare CSV
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(['ID', 'Date', 'Staff Name', 'Website', 'Plan', 'Price', 'Amount', 'Status'])
    for s in filtered:
        date_str = s['date'].isoformat() if s['date'] else ''
        writer.writerow([s['id'], date_str, s['staff_name'] or '', s['product'] or '', s['plan'] or '', str(s['price'] or ''), str(s.get('amount') or ''), s.get('plan_status') or ''])

    resp = HttpResponse(output.getvalue(), content_type='text/csv')
    resp['Content-Disposition'] = 'attachment; filename="sales_export.csv"'
    return resp


def export_sales_xlsx_view(request):
    """Export filtered sales as XLSX. Requires openpyxl."""
    if not OPENPYXL_AVAILABLE:
        return HttpResponse('openpyxl is required to export XLSX. Install it: pip install openpyxl', status=501)

    # load rows (same as CSV)
    q = "SELECT id, date, product, staff_name, plan, price, plan_status FROM dashboard_sale ORDER BY date DESC"
    rows = []
    with connection.cursor() as cursor:
        cursor.execute(q)
        for r in cursor.fetchall():
            (sid, sdate, product, staff_name, plan, price_raw, plan_status) = r
            amt = _compute_amount_decimal(price_raw)
            rows.append({
                'id': sid,
                'date': sdate,
                'product': product,
                'staff_name': staff_name,
                'plan': plan,
                'price': price_raw,
                'plan_status': plan_status,
                'amount': amt,
            })

    # apply filters (same as CSV)
    staff_name = request.GET.get('staff_name', '').strip()
    plan = request.GET.get('plan', '').strip()
    date_from = request.GET.get('date_from', '').strip()
    date_to = request.GET.get('date_to', '').strip()

    filtered = rows
    if staff_name:
        filtered = [s for s in filtered if s['staff_name'] and staff_name.lower() in s['staff_name'].lower()]
    if plan and plan != 'All plans':
        filtered = [s for s in filtered if s['plan'] and s['plan'].lower() == plan.lower()]
    if date_from:
        try:
            df = datetime.strptime(date_from, '%Y-%m-%d').date()
            filtered = [s for s in filtered if s['date'] and s['date'] >= df]
        except Exception:
            pass
    if date_to:
        try:
            dt = datetime.strptime(date_to, '%Y-%m-%d').date()
            filtered = [s for s in filtered if s['date'] and s['date'] <= dt]
        except Exception:
            pass

    wb = Workbook()
    ws = wb.active
    ws.title = 'Sales'
    headers = ['ID', 'Date', 'Staff Name', 'Website', 'Plan', 'Price', 'Amount', 'Status']
    ws.append(headers)
    for s in filtered:
        date_val = s['date'] if s['date'] else ''
        ws.append([s['id'], date_val, s['staff_name'] or '', s['product'] or '', s['plan'] or '', float(s['price'] or 0), float(s.get('amount') or 0), s.get('plan_status') or ''])

    stream = io.BytesIO()
    wb.save(stream)
    stream.seek(0)
    resp = HttpResponse(stream.read(), content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp['Content-Disposition'] = 'attachment; filename="sales_export.xlsx"'
    return resp


def upload_sales_view(request):
    """Simple CSV/XLSX upload for bulk creating Sale rows.

    Accepts a file upload via POST named `file`. Validates each row and on
    success does a bulk_create of `Sale` objects. The expected columns are
    (case-insensitive): `date`, `product`, `staff_name`, `plan`, `price`, `plan_status`.
    Date formats accepted: YYYY-MM-DD or DD-MM-YYYY.
    """
    if request.method == 'POST':
        uploaded = request.FILES.get('file')
        if not uploaded:
            messages.error(request, 'No file uploaded.')
            return render(request, 'upload_sales.html', {})

        content = uploaded.read()
        filename = (uploaded.name or '').lower()
        rows = []
        errors = []

        def parse_date_str(s):
            if not s:
                return None
            s = s.strip()
            for fmt in ('%Y-%m-%d', '%d-%m-%Y'):
                try:
                    return datetime.strptime(s, fmt).date()
                except Exception:
                    continue
            return None

        try:
            if filename.endswith('.csv') or uploaded.content_type in ('text/csv', 'application/csv'):
                text = None
                try:
                    text = content.decode('utf-8-sig')
                except Exception:
                    text = content.decode('latin-1')
                reader = csv.DictReader(io.StringIO(text))
                for i, r in enumerate(reader, start=2):
                    # normalize keys
                    lower = {k.strip().lower(): (v or '').strip() for k, v in r.items()}
                    dt = parse_date_str(lower.get('date') or lower.get('date '))
                    price_raw = lower.get('price', '')
                    price_val = None
                    if price_raw:
                        try:
                            price_val = float(price_raw)
                        except Exception:
                            errors.append(f'Row {i}: invalid price "{price_raw}"')
                    plan = lower.get('plan', '')
                    product = lower.get('product', '')
                    staff = lower.get('staff_name', '') or lower.get('staff', '')
                    status = lower.get('plan_status', '') or lower.get('status', '')
                    if not dt:
                        errors.append(f'Row {i}: invalid/missing date "{r.get("date")}"')
                    rows.append({'date': dt, 'product': product, 'staff_name': staff, 'plan': plan, 'price': price_val or 0, 'plan_status': status})

            else:
                # try excel
                if not OPENPYXL_AVAILABLE:
                    messages.error(request, 'openpyxl is required to import XLSX files. Install it in your environment.')
                    return render(request, 'upload_sales.html', {})
                from openpyxl import load_workbook
                wb = load_workbook(filename=io.BytesIO(content), read_only=True, data_only=True)
                ws = wb.active
                headers = []
                for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
                    if i == 1:
                        headers = [str(c).strip().lower() if c is not None else '' for c in row]
                        continue
                    if not any(row):
                        continue
                    mapped = {}
                    for h, c in zip(headers, row):
                        mapped[h] = (str(c).strip() if c is not None else '')
                    dt = parse_date_str(mapped.get('date', ''))
                    price_raw = mapped.get('price', '')
                    price_val = None
                    if price_raw:
                        try:
                            price_val = float(price_raw)
                        except Exception:
                            errors.append(f'Excel row {i}: invalid price "{price_raw}"')
                    plan = mapped.get('plan', '')
                    product = mapped.get('product', '')
                    staff = mapped.get('staff_name', '') or mapped.get('staff', '')
                    status = mapped.get('plan_status', '') or mapped.get('status', '')
                    if not dt:
                        errors.append(f'Excel row {i}: invalid/missing date "{mapped.get("date")}"')
                    rows.append({'date': dt, 'product': product, 'staff_name': staff, 'plan': plan, 'price': price_val or 0, 'plan_status': status})

        except Exception as e:
            messages.error(request, f'Failed to parse file: {e}')
            return render(request, 'upload_sales.html', {'errors': errors})

        if errors:
            return render(request, 'upload_sales.html', {'errors': errors, 'sample_rows': rows[:5]})

        # create Sale objects
        created = []
        try:
            objs = []
            for r in rows:
                if not r.get('date'):
                    continue
                objs.append(Sale(date=r['date'], product=r.get('product') or 'Website', staff_name=r.get('staff_name') or '', plan=r.get('plan') or '', price=r.get('price') or 0, plan_status=r.get('plan_status') or ''))
            if objs:
                Sale.objects.bulk_create(objs)
                messages.success(request, f'Imported {len(objs)} rows successfully.')
            else:
                messages.info(request, 'No valid rows found to import.')
        except Exception as e:
            messages.error(request, f'Error saving rows: {e}')
            return render(request, 'upload_sales.html', {'errors': [str(e)]})

        return redirect('dashboard_history')

    return render(request, 'upload_sales.html', {})


def _sample_sales():
    today = date.today()
    data = []
    for i in range(6, 0, -1):
        d = today - timedelta(days=30 * i)
        data.append({'date': d.replace(day=1), 'amount': (i * 1000) + (i * 50), 'product': 'Demo Product'})
    return data


def dashboard_view(request):
    qs = Sale.objects.all()
    if qs.exists():
        rows = []
        for s in qs:
            try:
                amt = _compute_amount_decimal(s.price) or Decimal('0.00')
                rows.append({'date': s.date, 'amount': float(amt)})
            except Exception:
                rows.append({'date': s.date, 'amount': 0.0})
    else:
        rows = _sample_sales()

    agg = {}
    for r in rows:
        key = r['date'].strftime('%Y-%m')
        agg.setdefault(key, 0)
        agg[key] += float(r['amount'])

    months = sorted(agg.keys())
    values = [agg[m] for m in months]

    fig = go.Figure(
        data=[go.Bar(x=months, y=values, marker_color='rgb(55, 83, 109)')],
        layout=go.Layout(title='Sales by Month', xaxis={'title': 'Month'}, yaxis={'title': 'Sales (USD)'})
    )

    plot_json = json.dumps(fig, cls=plotly.utils.PlotlyJSONEncoder)

    total = sum(values) if values else 0
    last_month = values[-1] if values else 0

    context = {
        'plot_json': plot_json,
        'total_sales': total,
        'last_month_sales': last_month,
        'months': months,
        'values': values,
        'pairs': list(zip(months, values)),
    }

    return render(request, 'admin/custom_dashboard.html', context)


def standalone_dashboard_view(request):
    qs = Sale.objects.all()
    if qs.exists():
        rows = []
        for s in qs:
            try:
                amt = _compute_amount_decimal(s.price) or Decimal('0.00')
                rows.append({'date': s.date, 'amount': float(amt)})
            except Exception:
                rows.append({'date': s.date, 'amount': 0.0})
    else:
        rows = _sample_sales()

    agg = {}
    for r in rows:
        key = r['date'].strftime('%Y-%m')
        agg.setdefault(key, 0)
        agg[key] += float(r['amount'])

    months = sorted(agg.keys())
    values = [agg[m] for m in months]

    fig = go.Figure(
        data=[go.Bar(x=months, y=values, marker_color='rgb(55, 83, 109)')],
        layout=go.Layout(title='Sales by Month', xaxis={'title': 'Month'}, yaxis={'title': 'Sales (USD)'})
    )

    plot_json = json.dumps(fig, cls=plotly.utils.PlotlyJSONEncoder)

    total = sum(values) if values else 0
    last_month = values[-1] if values else 0

    context = {
        'plot_json': plot_json,
        'total_sales': total,
        'last_month_sales': last_month,
        'months': months,
        'values': values,
        'pairs': list(zip(months, values)),
    }

    return render(request, 'custom_dashboard.html', context)


def homepage_view(request):
    if request.method == 'POST':
        website_name = request.POST.get('website_name', 'Website')
        date_str = request.POST.get('date')
        plan = request.POST.get('plan', '')
        staff_name = request.POST.get('staff_name', '')
        plan_status = request.POST.get('plan_status', '')

        try:
            sale_date = datetime.strptime(date_str, '%Y-%m-%d').date() if date_str else date.today()
        except Exception:
            sale_date = date.today()

        price_str = request.POST.get('price', '').strip()
        base = None
        if price_str:
            try:
                base = float(price_str)
            except Exception:
                base = None

        if base is None:
            prices = {'Gold': 1200.0, 'Silver': 800.0, 'Diamond': 2500.0}
            base = prices.get(plan, 500.0)
        # store price (discount removed from model)
        Sale.objects.create(
            date=sale_date,
            product=website_name or 'Website',
            price=base or 0,
            staff_name=staff_name,
            plan=plan,
            plan_status=plan_status,
        )
        messages.success(request, 'Sale record added successfully.')
        return redirect(reverse('homepage'))

    return render(request, 'HomePage.html', {})

def dashboard_view(request):
    # Try to load real sales from DB; fall back to sample data when empty
    qs = Sale.objects.all()
    if qs.exists():
        rows = []
        for s in qs:
            try:
                base = Decimal(s.price or 0)
                amt = base.quantize(Decimal('0.01'))
                if amt < 0:
                    amt = Decimal('0.00')
                rows.append({
                    'date': s.date,
                    'amount': float(amt),
                    'product': getattr(s, 'product', 'Unknown'),
                    'staff_name': getattr(s, 'staff_name', 'Unknown'),
                    'plan': getattr(s, 'plan', 'Unknown'),
                })
            except Exception:
                rows.append({'date': s.date, 'amount': 0.0, 'product': 'Unknown', 'staff_name': 'Unknown', 'plan': 'Unknown'})
    else:
        rows = _sample_sales()

    # Staff vs Month (main chart)
    staff_month = {}
    months_set = set()
    for r in rows:
        month = r['date'].strftime('%Y-%m')
        months_set.add(month)
        staff = r.get('staff_name', 'Unknown')
        staff_month.setdefault(staff, {})
        staff_month[staff][month] = staff_month[staff].get(month, 0) + r['amount']
    months = sorted(months_set)
    staff_traces = []
    for staff, mapping in staff_month.items():
        y = [mapping.get(m, 0.0) for m in months]
        staff_traces.append(go.Bar(name=staff, x=months, y=y))
    fig_staff = go.Figure(data=staff_traces, layout=go.Layout(title='Staff vs Month', xaxis={'title': 'Month'}, yaxis={'title': 'Sales (USD)'}))
    plot_json_staff = json.dumps(fig_staff, cls=plotly.utils.PlotlyJSONEncoder)

    # Plan Popularity Over Time
    plan_set = set(r.get('plan', 'Unknown') for r in rows)
    plan_names = sorted(list(plan_set))
    plan_month_counts = {p: {m: 0 for m in months} for p in plan_names}
    for r in rows:
        month = r['date'].strftime('%Y-%m')
        plan = r.get('plan', 'Unknown')
        plan_month_counts[plan][month] = plan_month_counts[plan].get(month, 0) + 1
    plan_traces = []
    for p in plan_names:
        y = [plan_month_counts.get(p, {}).get(m, 0) for m in months]
        plan_traces.append(go.Bar(name=p, x=months, y=y))
    fig_plan = go.Figure(data=plan_traces, layout=go.Layout(title='Plan Popularity Over Time', xaxis={'title': 'Month'}, yaxis={'title': 'Count'}))
    plot_json_plan = json.dumps(fig_plan, cls=plotly.utils.PlotlyJSONEncoder)

    # Sales By Product (Pie)
    product_totals = {}
    for r in rows:
        prod = r.get('product', 'Unknown')
        product_totals[prod] = product_totals.get(prod, 0.0) + r['amount']
    product_labels = list(product_totals.keys())
    product_values = [round(product_totals[k], 2) for k in product_labels]
    fig_product = go.Figure(data=[go.Pie(labels=product_labels, values=product_values)], layout=go.Layout(title='Sales By Product'))
    plot_json_product = json.dumps(fig_product, cls=plotly.utils.PlotlyJSONEncoder)

    # Top Performing Staff (Horizontal Bar)
    staff_totals = {}
    for r in rows:
        staff = r.get('staff_name', 'Unknown')
        staff_totals[staff] = staff_totals.get(staff, 0.0) + r['amount']
    top_staff = sorted(staff_totals.items(), key=lambda x: x[1], reverse=True)[:10]
    staff_names = [t[0] for t in top_staff]
    staff_values = [round(t[1], 2) for t in top_staff]
    fig_top_staff = go.Figure(data=[go.Bar(y=staff_names, x=staff_values, orientation='h')], layout=go.Layout(title='Top Performing Staff', xaxis={'title': 'Sales (USD)'}, yaxis={'title': 'Staff'}))
    plot_json_top_staff = json.dumps(fig_top_staff, cls=plotly.utils.PlotlyJSONEncoder)

    # Debug print statements for chart data
    print("[DEBUG] Total rows:", len(rows))
    print("[DEBUG] Months:", months)
    print("[DEBUG] Staff month data:", staff_month)
    print("[DEBUG] Staff traces count:", len(staff_traces))
    print("[DEBUG] Plan set:", plan_set)
    print("[DEBUG] Plan names:", plan_names)
    print("[DEBUG] Plan month counts:", plan_month_counts)
    print("[DEBUG] Plan traces:", plan_traces)
    print("[DEBUG] Product totals:", product_totals)
    print("[DEBUG] Product labels:", product_labels)
    print("[DEBUG] Product values:", product_values)
    print("[DEBUG] Staff totals:", staff_totals)
    print("[DEBUG] Top staff:", top_staff)
    print("[DEBUG] Top staff names:", staff_names)
    print("[DEBUG] Top staff values:", staff_values)
    print("[DEBUG] plot_json_plan length:", len(plot_json_plan))
    print("[DEBUG] plot_json_product length:", len(plot_json_product))
    print("[DEBUG] plot_json_top_staff length:", len(plot_json_top_staff))

    context = {
        'plot_json_staff': plot_json_staff,
        'plot_json_plan': plot_json_plan,
        'plot_json_product': plot_json_product,
        'plot_json_top_staff': plot_json_top_staff,
        'months': months,
    }

    return render(request, 'admin/custom_dashboard.html', context)


def standalone_dashboard_view(request):
    """Public-facing custom dashboard (not in Django admin).
    Reuses the same sales aggregation as the admin dashboard but renders a
    custom template and styling at /dashboard/.
    """
    qs = Sale.objects.all()
    if qs.exists():
        rows = []
        for s in qs:
            try:
                base = Decimal(s.price or 0)
                amt = base.quantize(Decimal('0.01'))
                if amt < 0:
                    amt = Decimal('0.00')
                rows.append({'date': s.date, 'amount': float(amt)})
            except Exception:
                rows.append({'date': s.date, 'amount': 0.0})
    else:
        rows = _sample_sales()

    agg = {}
    for r in rows:
        key = r['date'].strftime('%Y-%m')
        agg.setdefault(key, 0)
        agg[key] += float(r['amount'])

    months = sorted(agg.keys())
    values = [agg[m] for m in months]

    fig = go.Figure(
        data=[go.Bar(x=months, y=values, marker_color='rgb(55, 83, 109)')],
        layout=go.Layout(title='Sales by Month', xaxis={'title': 'Month'}, yaxis={'title': 'Sales (USD)'})
    )

    plot_json = json.dumps(fig, cls=plotly.utils.PlotlyJSONEncoder)

    # additional small aggregates for display cards
    total = sum(values) if values else 0
    last_month = values[-1] if values else 0

    context = {
        'plot_json': plot_json,
        'total_sales': total,
        'last_month_sales': last_month,
        'months': months,
        'values': values,
        'pairs': list(zip(months, values)),
    }

    return render(request, 'custom_dashboard.html', context)


def homepage_view(request):
    """Render the homepage and handle a simple form that creates a Sale.
    The form fields are: website_name, date, plan. We map plan -> price
    with sensible defaults and store a Sale(record) with computed amount.
    """
    logger = logging.getLogger(__name__)
    logger.info('homepage_view called: method=%s path=%s', request.method, request.path)

    if request.method == 'POST':
        website_name = request.POST.get('website_name', 'Website')
        date_str = request.POST.get('date')
        plan = request.POST.get('plan', '')
        staff_name = request.POST.get('staff_name', '')
        plan_status = request.POST.get('plan_status', '')

        # parse date
        try:
            sale_date = datetime.strptime(date_str, '%Y-%m-%d').date() if date_str else date.today()
        except Exception:
            sale_date = date.today()

        # If the frontend provides an explicit price field, use it. Otherwise
        # fall back to the legacy plan->price mapping.
        price_str = request.POST.get('price', '').strip()
        base = None
        if price_str:
            try:
                base = float(price_str)
            except Exception:
                base = None

        if base is None:
            prices = {'Gold': 1200.0, 'Silver': 800.0, 'Diamond': 2500.0}
            base = prices.get(plan, 500.0)
        # discount removed; amount is derived from price only
        amount = max(0.0, base)

        # create Sale with form fields; include the explicit price (may be 0)
        Sale.objects.create(
            date=sale_date,
            product=website_name or 'Website',
            price=base or 0,
            staff_name=staff_name,
            plan=plan,
            plan_status=plan_status,
        )
        messages.success(request, 'Sale record added successfully.')
        return redirect(reverse('homepage'))

    # Render the real homepage on GET
    return render(request, 'HomePage.html', {})
