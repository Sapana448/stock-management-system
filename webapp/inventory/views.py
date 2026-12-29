from django.db import transaction
from django.forms import formset_factory
from decimal import Decimal
from .models import Product, Purchase, Sale, Supplier, Customer, CustomerPayment,SupplierPayment
from .models import (
    CustomerPaymentAllocation,
    SupplierPaymentAllocation,
)
from .forms import PurchaseForm, SaleForm, SupplierForm, CustomerForm, CustomerPaymentForm, SupplierPaymentForm
from .forms import (
    CustomerPaymentAllocationFormSet,
    SupplierPaymentAllocationFormSet
)
from django.db.models import Sum, F, ExpressionWrapper, DecimalField
from django.shortcuts import get_object_or_404, redirect
from django.contrib import messages
from .models import Product
from decimal import Decimal

from django.db.models import Sum, F, ExpressionWrapper, DecimalField
from django.shortcuts import render

from .models import Product, Purchase, Sale



def dashboard(request):
    # Total sales amount
    sales_total = Sale.objects.aggregate(
        total=Sum(
            ExpressionWrapper(
                F("quantity") * F("unit_price"),
                output_field=DecimalField(max_digits=20, decimal_places=2)
            )
        )
    )["total"] or Decimal("0.00")

    # Total purchase cost
    purchases_total = Purchase.objects.aggregate(
        total=Sum(
            ExpressionWrapper(
                F("quantity") * F("unit_cost"),
                output_field=DecimalField(max_digits=20, decimal_places=2)
            )
        )
    )["total"] or Decimal("0.00")

    # Money received from customers
    sales_paid = Sale.objects.aggregate(
        total=Sum("amount_paid")
    )["total"] or Decimal("0.00")

    additional_customer_payments = CustomerPayment.objects.aggregate(
        total=Sum("amount")
    )["total"] or Decimal("0.00")

    money_received = sales_paid + additional_customer_payments

    # Money paid to suppliers
    purchases_paid = Purchase.objects.aggregate(
        total=Sum("amount_paid")
    )["total"] or Decimal("0.00")

    additional_supplier_payments = SupplierPayment.objects.aggregate(
        total=Sum("amount")
    )["total"] or Decimal("0.00")

    money_paid = purchases_paid + additional_supplier_payments

    # Outstanding balances
    customer_outstanding = sales_total - money_received
    supplier_outstanding = purchases_total - money_paid

    # Calculate current stock for each active product
    low_stock_products = []

    products = Product.objects.filter(status="Active")

    for product in products:
        purchased = product.purchases.aggregate(
            total=Sum("quantity")
        )["total"] or Decimal("0")

        sold = product.sales.aggregate(
            total=Sum("quantity")
        )["total"] or Decimal("0")

        current_stock = product.opening_stock + purchased - sold

        if current_stock <= product.reorder_level:
            low_stock_products.append({
                "name": product.product_name,
                "stock": current_stock,
                "reorder_level": product.reorder_level,
            })

    context = {
        "total_products": products.count(),
        "sales_total": sales_total,
        "purchases_total": purchases_total,
        "money_received": money_received,
        "money_paid": money_paid,
        "customer_outstanding": customer_outstanding,
        "supplier_outstanding": supplier_outstanding,
        "low_stock_count": len(low_stock_products),
        "low_stock_products": low_stock_products,
    }

    return render(request, "inventory/dashboard.html", context)

def product_list(request):
    search = request.GET.get("search", "")

    products = Product.objects.all().order_by("product_name")

    if search:
        products = products.filter(product_name__icontains=search)

    return render(
        request,
        "inventory/products.html",
        {"products": products, "search": search}
    )


def product_add(request):
    if request.method == "POST":
        product = Product(
            product_id=request.POST.get("product_id"),
            product_name=request.POST.get("product_name"),
            category=request.POST.get("category", ""),
            brand=request.POST.get("brand", ""),
            unit=request.POST.get("unit", ""),
            opening_stock=request.POST.get("opening_stock", 0),
            opening_cost=request.POST.get("opening_cost", 0),
            selling_price=request.POST.get("selling_price", 0),
            reorder_level=request.POST.get("reorder_level", 0),
            status=request.POST.get("status", "Active"),
        )

        product.save()
        messages.success(request, "Product added successfully!")
        return redirect("product_list")

    return render(request, "inventory/product_form.html")

def product_edit(request, product_id):
    product = get_object_or_404(Product, product_id=product_id)

    if request.method == "POST":
        product.product_name = request.POST.get("product_name")
        product.category = request.POST.get("category", "")
        product.brand = request.POST.get("brand", "")
        product.unit = request.POST.get("unit", "")
        product.opening_stock = request.POST.get("opening_stock", 0)
        product.opening_cost = request.POST.get("opening_cost", 0)
        product.selling_price = request.POST.get("selling_price", 0)
        product.reorder_level = request.POST.get("reorder_level", 0)
        product.status = request.POST.get("status", "Active")

        product.save()

        messages.success(request, "Product updated successfully!")
        return redirect("product_list")

    return render(
        request,
        "inventory/product_edit.html",
        {"product": product}
    )

def purchase_list(request):
    purchases = Purchase.objects.select_related(
        "supplier", "product"
    ).order_by("-date")

    return render(
        request,
        "inventory/purchases.html",
        {"purchases": purchases}
    )


def purchase_add(request):
    if request.method == "POST":
        form = PurchaseForm(request.POST)

        if form.is_valid():
            form.save()
            messages.success(request, "Purchase recorded successfully!")
            return redirect("purchase_list")
    else:
        form = PurchaseForm()

    return render(
        request,
        "inventory/purchase_form.html",
        {"form": form}
    )

def purchase_edit(request, purchase_id):
    purchase = get_object_or_404(
        Purchase,
        purchase_id=purchase_id
    )

    if request.method == "POST":
        form = PurchaseForm(request.POST, instance=purchase)

        if form.is_valid():
            form.save()
            messages.success(request, "Purchase updated successfully!")
            return redirect("purchase_list")

    else:
        form = PurchaseForm(instance=purchase)

    return render(
        request,
        "inventory/purchase_edit.html",
        {
            "form": form,
            "purchase": purchase
        }
    )
def purchase_delete(request, purchase_id):
    if request.method == "POST":
        purchase = get_object_or_404(Purchase, purchase_id=purchase_id)
        purchase.delete()

        messages.success(request, "Purchase deleted successfully!")
        return redirect("purchase_list")

    return redirect("purchase_list")

def sale_list(request):
    sales = Sale.objects.select_related(
        "customer", "product"
    ).order_by("-date")

    return render(request, "inventory/sales.html", {
        "sales": sales
    })


def sale_add(request):
    if request.method == "POST":
        form = SaleForm(request.POST)

        if form.is_valid():
            sale = form.save(commit=False)

            # Calculate available stock
            product = sale.product

            purchased = Purchase.objects.filter(
                product=product
            ).aggregate(total=Sum("quantity"))["total"] or 0

            sold = Sale.objects.filter(
                product=product
            ).aggregate(total=Sum("quantity"))["total"] or 0

            available_stock = (
                product.opening_stock + purchased - sold
            )

            if sale.quantity > available_stock:
                form.add_error(
                    "quantity",
                    f"Only {available_stock} units are available."
                )
            else:
                sale.save()
                messages.success(request, "Sale added successfully!")
                return redirect("sale_list")

    else:
        form = SaleForm()

    return render(request, "inventory/sale_form.html", {
        "form": form
    })

def sale_edit(request, sale_id):
    sale = get_object_or_404(Sale, sale_id=sale_id)

    if request.method == "POST":
        form = SaleForm(request.POST, instance=sale)

        if form.is_valid():
            updated_sale = form.save(commit=False)

            product = updated_sale.product

            purchased = Purchase.objects.filter(
                product=product
            ).aggregate(total=Sum("quantity"))["total"] or 0

            sold = Sale.objects.filter(
                product=product
            ).exclude(
                sale_id=sale_id
            ).aggregate(total=Sum("quantity"))["total"] or 0

            available_stock = (
                product.opening_stock + purchased - sold
            )

            if updated_sale.quantity > available_stock:
                form.add_error(
                    "quantity",
                    f"Only {available_stock} units are available."
                )
            else:
                updated_sale.save()
                messages.success(request, "Sale updated successfully!")
                return redirect("sale_list")

    else:
        form = SaleForm(instance=sale)

    return render(request, "inventory/sale_form.html", {
        "form": form,
        "sale": sale
    })
def sale_delete(request, sale_id):
    if request.method == "POST":
        sale = get_object_or_404(Sale, sale_id=sale_id)
        sale.delete()

        messages.success(request, "Sale deleted successfully!")
        return redirect("sale_list")

    return redirect("sale_list")


def supplier_list(request):
    suppliers = Supplier.objects.all().order_by("supplier_name")

    return render(request, "inventory/suppliers.html", {
        "suppliers": suppliers
    })


def supplier_add(request):
    if request.method == "POST":
        form = SupplierForm(request.POST)

        if form.is_valid():
            form.save()
            messages.success(request, "Supplier added successfully!")
            return redirect("supplier_list")
    else:
        form = SupplierForm()

    return render(request, "inventory/supplier_form.html", {
        "form": form
    })

def supplier_edit(request, supplier_id):
    supplier = get_object_or_404(
        Supplier,
        supplier_id=supplier_id
    )

    if request.method == "POST":
        form = SupplierForm(request.POST, instance=supplier)

        if form.is_valid():
            form.save()
            messages.success(request, "Supplier updated successfully!")
            return redirect("supplier_list")

    else:
        form = SupplierForm(instance=supplier)

    return render(request, "inventory/supplier_form.html", {
        "form": form,
        "supplier": supplier
    })

def supplier_delete(request, supplier_id):
    if request.method == "POST":
        supplier = get_object_or_404(
            Supplier,
            supplier_id=supplier_id
        )

        try:
            supplier.delete()
            messages.success(request, "Supplier deleted successfully!")

        except Exception:
            messages.error(
                request,
                "Cannot delete this supplier because it is linked to existing purchases or payments."
            )

        return redirect("supplier_list")

    return redirect("supplier_list")


def customer_list(request):
    customers = Customer.objects.all().order_by("customer_name")

    return render(request, "inventory/customers.html", {
        "customers": customers
    })

def customer_add(request):
    if request.method == "POST":
        form = CustomerForm(request.POST)

        if form.is_valid():
            form.save()
            messages.success(request, "Customer added successfully!")
            return redirect("customer_list")
    else:
        form = CustomerForm()

    return render(request, "inventory/customer_form.html", {
        "form": form
    })

def customer_edit(request, customer_id):
    customer = get_object_or_404(
        Customer,
        customer_id=customer_id
    )

    if request.method == "POST":
        form = CustomerForm(request.POST, instance=customer)

        if form.is_valid():
            form.save()
            messages.success(request, "Customer updated successfully!")
            return redirect("customer_list")

    else:
        form = CustomerForm(instance=customer)

    return render(request, "inventory/customer_form.html", {
        "form": form,
        "customer": customer
    })


def customer_delete(request, customer_id):
    if request.method == "POST":
        customer = get_object_or_404(
            Customer,
            customer_id=customer_id
        )

        try:
            customer.delete()
            messages.success(request, "Customer deleted successfully!")

        except Exception:
            messages.error(
                request,
                "Cannot delete this customer because they are linked to existing sales or payments."
            )

        return redirect("customer_list")

    return redirect("customer_list")
# Customer Payment List

def customer_payment_list(request):
    payments = CustomerPayment.objects.select_related(
        "customer"
    ).prefetch_related("allocations__sale").order_by("-date")

    return render(request, "inventory/customer_payments.html", {
        "payments": payments
    })


def customer_payment_add(request):
    if request.method == "POST":
        form = CustomerPaymentForm(request.POST)

        if form.is_valid():
            payment = form.save(commit=False)
            formset = CustomerPaymentAllocationFormSet(
                request.POST, instance=payment
            )

            if formset.is_valid():
                allocations = [
                    item for item in formset.cleaned_data
                    if item and not item.get("DELETE") and item.get("sale")
                ]

                allocated_total = sum(
                    (item["amount"] for item in allocations),
                    Decimal("0")
                )

                if allocated_total != payment.amount:
                    formset.add_error(
                        None,
                        "Total allocated amount must equal payment amount."
                    )
                else:
                    valid = True

                    for item in allocations:
                        sale = item["sale"]
                        amount = item["amount"]

                        previous = (
                            CustomerPaymentAllocation.objects
                            .filter(sale=sale)
                            .aggregate(total=Sum("amount"))["total"]
                            or Decimal("0")
                        )

                        remaining = (
                            sale.total_amount - sale.amount_paid - previous
                        )

                        if sale.customer_id != payment.customer_id:
                            formset.add_error(
                                None, "Selected sale belongs to another customer."
                            )
                            valid = False
                            break

                        if amount > remaining:
                            formset.add_error(
                                None,
                                f"Allocation exceeds remaining balance for sale {sale.sale_id}."
                            )
                            valid = False
                            break

                    if valid:
                        with transaction.atomic():
                            payment.save()
                            formset.save()

                        messages.success(
                            request, "Customer payment added successfully!"
                        )
                        return redirect("customer_payment_list")
    else:
        form = CustomerPaymentForm()
        formset = CustomerPaymentAllocationFormSet()

    if request.method == "POST" and form.is_valid():
        pass

    if request.method == "POST" and "formset" not in locals():
        formset = CustomerPaymentAllocationFormSet(request.POST)

    return render(request, "inventory/customer_payment_form.html", {
        "form": form,
        "formset": formset
    })


def customer_payment_edit(request, payment_id):
    payment = get_object_or_404(CustomerPayment, payment_id=payment_id)

    if request.method == "POST":
        form = CustomerPaymentForm(request.POST, instance=payment)
        formset = CustomerPaymentAllocationFormSet(
            request.POST, instance=payment
        )

        if form.is_valid() and formset.is_valid():
            allocations = [
                item for item in formset.cleaned_data
                if item and not item.get("DELETE") and item.get("sale")
            ]

            allocated_total = sum(
                (item["amount"] for item in allocations),
                Decimal("0")
            )

            if allocated_total != form.cleaned_data["amount"]:
                formset.add_error(
                    None,
                    "Total allocated amount must equal payment amount."
                )
            else:
                valid = True

                for item in allocations:
                    sale = item["sale"]
                    amount = item["amount"]

                    previous = (
                        CustomerPaymentAllocation.objects
                        .filter(sale=sale)
                        .exclude(payment=payment)
                        .aggregate(total=Sum("amount"))["total"]
                        or Decimal("0")
                    )

                    remaining = (
                        sale.total_amount - sale.amount_paid - previous
                    )

                    if sale.customer_id != form.cleaned_data["customer"].customer_id:
                        formset.add_error(
                            None, "Selected sale belongs to another customer."
                        )
                        valid = False
                        break

                    if amount > remaining:
                        formset.add_error(
                            None,
                            f"Allocation exceeds remaining balance for sale {sale.sale_id}."
                        )
                        valid = False
                        break

                if valid:
                    with transaction.atomic():
                        form.save()
                        formset.save()

                    messages.success(
                        request, "Customer payment updated successfully!"
                    )
                    return redirect("customer_payment_list")

    else:
        form = CustomerPaymentForm(instance=payment)
        formset = CustomerPaymentAllocationFormSet(instance=payment)

    return render(request, "inventory/customer_payment_form.html", {
        "form": form,
        "formset": formset,
        "payment": payment
    })


def customer_payment_delete(request, payment_id):
    if request.method == "POST":
        payment = get_object_or_404(CustomerPayment, payment_id=payment_id)
        payment.delete()
        messages.success(request, "Customer payment deleted successfully!")

    return redirect("customer_payment_list")


def supplier_payment_list(request):
    payments = SupplierPayment.objects.select_related(
        "supplier"
    ).prefetch_related("allocations__purchase").order_by("-date")

    return render(request, "inventory/supplier_payments.html", {
        "payments": payments
    })


def supplier_payment_add(request):
    if request.method == "POST":
        form = SupplierPaymentForm(request.POST)

        if form.is_valid():
            payment = form.save(commit=False)
            formset = SupplierPaymentAllocationFormSet(
                request.POST, instance=payment
            )

            if formset.is_valid():
                allocations = [
                    item for item in formset.cleaned_data
                    if item and not item.get("DELETE") and item.get("purchase")
                ]

                allocated_total = sum(
                    (item["amount"] for item in allocations),
                    Decimal("0")
                )

                if allocated_total != payment.amount:
                    formset.add_error(
                        None,
                        "Total allocated amount must equal payment amount."
                    )
                else:
                    valid = True

                    for item in allocations:
                        purchase = item["purchase"]
                        amount = item["amount"]

                        previous = (
                            SupplierPaymentAllocation.objects
                            .filter(purchase=purchase)
                            .aggregate(total=Sum("amount"))["total"]
                            or Decimal("0")
                        )

                        remaining = (
                            purchase.total_cost - purchase.amount_paid - previous
                        )

                        if purchase.supplier_id != payment.supplier_id:
                            formset.add_error(
                                None, "Selected purchase belongs to another supplier."
                            )
                            valid = False
                            break

                        if amount > remaining:
                            formset.add_error(
                                None,
                                f"Allocation exceeds remaining balance for purchase {purchase.purchase_id}."
                            )
                            valid = False
                            break

                    if valid:
                        with transaction.atomic():
                            payment.save()
                            formset.save()

                        messages.success(
                            request, "Supplier payment added successfully!"
                        )
                        return redirect("supplier_payment_list")
    else:
        form = SupplierPaymentForm()
        formset = SupplierPaymentAllocationFormSet()

    if request.method == "POST" and "formset" not in locals():
        formset = SupplierPaymentAllocationFormSet(request.POST)

    return render(request, "inventory/supplier_payment_form.html", {
        "form": form,
        "formset": formset
    })


def supplier_payment_edit(request, payment_id):
    payment = get_object_or_404(SupplierPayment, payment_id=payment_id)

    if request.method == "POST":
        form = SupplierPaymentForm(request.POST, instance=payment)
        formset = SupplierPaymentAllocationFormSet(
            request.POST, instance=payment
        )

        if form.is_valid() and formset.is_valid():
            allocations = [
                item for item in formset.cleaned_data
                if item and not item.get("DELETE") and item.get("purchase")
            ]

            allocated_total = sum(
                (item["amount"] for item in allocations),
                Decimal("0")
            )

            if allocated_total != form.cleaned_data["amount"]:
                formset.add_error(
                    None,
                    "Total allocated amount must equal payment amount."
                )
            else:
                valid = True

                for item in allocations:
                    purchase = item["purchase"]
                    amount = item["amount"]

                    previous = (
                        SupplierPaymentAllocation.objects
                        .filter(purchase=purchase)
                        .exclude(payment=payment)
                        .aggregate(total=Sum("amount"))["total"]
                        or Decimal("0")
                    )

                    remaining = (
                        purchase.total_cost - purchase.amount_paid - previous
                    )

                    if purchase.supplier_id != form.cleaned_data["supplier"].supplier_id:
                        formset.add_error(
                            None, "Selected purchase belongs to another supplier."
                        )
                        valid = False
                        break

                    if amount > remaining:
                        formset.add_error(
                            None,
                            f"Allocation exceeds remaining balance for purchase {purchase.purchase_id}."
                        )
                        valid = False
                        break

                if valid:
                    with transaction.atomic():
                        form.save()
                        formset.save()

                    messages.success(
                        request, "Supplier payment updated successfully!"
                    )
                    return redirect("supplier_payment_list")

    else:
        form = SupplierPaymentForm(instance=payment)
        formset = SupplierPaymentAllocationFormSet(instance=payment)

    return render(request, "inventory/supplier_payment_form.html", {
        "form": form,
        "formset": formset,
        "payment": payment
    })


def supplier_payment_delete(request, payment_id):
    if request.method == "POST":
        payment = get_object_or_404(SupplierPayment, payment_id=payment_id)
        payment.delete()
        messages.success(request, "Supplier payment deleted successfully!")

    return redirect("supplier_payment_list")
