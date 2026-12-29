
from django.urls import path
from . import views

urlpatterns = [
    # Dashboard
    path("", views.dashboard, name="dashboard"),

    # Product Management
    path("products/", views.product_list, name="product_list"),
    path("products/add/", views.product_add, name="product_add"),
    path(
        "products/edit/<str:product_id>/",
        views.product_edit,
        name="product_edit"
    ),

    # Purchase Management
    path("purchases/", views.purchase_list, name="purchase_list"),
    path("purchases/add/", views.purchase_add, name="purchase_add"),
    path(
        "purchases/edit/<str:purchase_id>/",
        views.purchase_edit,
        name="purchase_edit"
    ),
    path(
        "purchases/delete/<str:purchase_id>/",
        views.purchase_delete,
        name="purchase_delete"
    ),

   # Sales Management
    path("sales/", views.sale_list, name="sale_list"),
    path("sales/add/", views.sale_add, name="sale_add"),
    path(
    "sales/edit/<str:sale_id>/",
    views.sale_edit,
    name="sale_edit"),
    path(
    "sales/delete/<str:sale_id>/",
    views.sale_delete,
    name="sale_delete"),

  # Supplier Management
    path("suppliers/", views.supplier_list, name="supplier_list"),
    path("suppliers/add/", views.supplier_add, name="supplier_add"),
    path(
    "suppliers/edit/<str:supplier_id>/",
    views.supplier_edit,
    name="supplier_edit"),
    path(
    "suppliers/delete/<str:supplier_id>/",
    views.supplier_delete,
    name="supplier_delete"),
    # Customer Management
    path("customers/", views.customer_list, name="customer_list"),
    path("customers/add/", views.customer_add, name="customer_add"),
    path(
    "customers/edit/<str:customer_id>/",
    views.customer_edit,
    name="customer_edit"
),
    path(
    "customers/delete/<str:customer_id>/",
    views.customer_delete,
    name="customer_delete"
),
# Customer Payment Management
    path(
    "customer-payments/",
    views.customer_payment_list,
    name="customer_payment_list"
),
    path(
    "customer-payments/add/",
    views.customer_payment_add,
    name="customer_payment_add"
),
    path(
    "customer-payments/edit/<str:payment_id>/",
    views.customer_payment_edit,
    name="customer_payment_edit"
),

    path(
    "customer-payments/delete/<str:payment_id>/",
    views.customer_payment_delete,
    name="customer_payment_delete"),

# Supplier Payment Management
    path(
    "supplier-payments/",
    views.supplier_payment_list,
    name="supplier_payment_list"),

    path(
    "supplier-payments/add/",
    views.supplier_payment_add,
    name="supplier_payment_add"),

    path(
    "supplier-payments/edit/<str:payment_id>/",
    views.supplier_payment_edit,
    name="supplier_payment_edit"),

    path(
    "supplier-payments/delete/<str:payment_id>/",
    views.supplier_payment_delete,
    name="supplier_payment_delete"),
]
