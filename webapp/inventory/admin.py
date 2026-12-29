
from django.contrib import admin
from .models import (
    Supplier,
    Customer,
    Product,
    Purchase,
    Sale,
    CustomerPayment,
    SupplierPayment,
)


@admin.register(Supplier)
class SupplierAdmin(admin.ModelAdmin):
    list_display = ("supplier_id", "supplier_name", "phone")
    search_fields = ("supplier_id", "supplier_name", "phone")


@admin.register(Customer)
class CustomerAdmin(admin.ModelAdmin):
    list_display = ("customer_id", "customer_name", "phone")
    search_fields = ("customer_id", "customer_name", "phone")


@admin.register(Product)
class ProductAdmin(admin.ModelAdmin):
    list_display = ("product_id", "product_name", "category", "selling_price", "status")
    search_fields = ("product_id", "product_name", "category")
    list_filter = ("status", "category")


@admin.register(Purchase)
class PurchaseAdmin(admin.ModelAdmin):
    list_display = ("purchase_id", "date", "supplier", "product", "quantity")
    search_fields = ("purchase_id", "product__product_name")
    list_filter = ("date",)


@admin.register(Sale)
class SaleAdmin(admin.ModelAdmin):
    list_display = ("sale_id", "date", "customer", "product", "quantity")
    search_fields = ("sale_id", "product__product_name")
    list_filter = ("date", "payment_type")


@admin.register(CustomerPayment)
class CustomerPaymentAdmin(admin.ModelAdmin):
    list_display = ("payment_id", "date", "customer", "amount", "method")
    list_filter = ("date", "method")


@admin.register(SupplierPayment)
class SupplierPaymentAdmin(admin.ModelAdmin):
    list_display = ("payment_id", "date", "supplier", "amount", "method")
    list_filter = ("date", "method")
