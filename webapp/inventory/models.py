
from django.db import models
from django.core.validators import MinValueValidator


# --------------------------------------------------
# SUPPLIER
# --------------------------------------------------

class Supplier(models.Model):
    supplier_id = models.CharField(max_length=30, primary_key=True)
    supplier_name = models.CharField(max_length=150)
    phone = models.CharField(max_length=20, blank=True)
    address = models.TextField(blank=True)
    pan_no = models.CharField(max_length=30, blank=True)
    opening_balance = models.DecimalField(
        max_digits=14, decimal_places=2, default=0
    )

    def __str__(self):
        return self.supplier_name


# --------------------------------------------------
# CUSTOMER
# --------------------------------------------------

class Customer(models.Model):
    customer_id = models.CharField(max_length=30, primary_key=True)
    customer_name = models.CharField(max_length=150)
    phone = models.CharField(max_length=20, blank=True)
    address = models.TextField(blank=True)
    pan_no = models.CharField(max_length=30, blank=True)
    credit_limit = models.DecimalField(
        max_digits=14, decimal_places=2, default=0
    )
    opening_balance = models.DecimalField(
        max_digits=14, decimal_places=2, default=0
    )

    def __str__(self):
        return self.customer_name


# --------------------------------------------------
# PRODUCT
# --------------------------------------------------

class Product(models.Model):
    STATUS_CHOICES = [
        ("Active", "Active"),
        ("Inactive", "Inactive"),
    ]

    product_id = models.CharField(max_length=30, primary_key=True)
    product_name = models.CharField(max_length=150)
    category = models.CharField(max_length=100, blank=True)
    brand = models.CharField(max_length=100, blank=True)
    unit = models.CharField(max_length=30, blank=True)

    opening_stock = models.DecimalField(
        max_digits=14, decimal_places=3, default=0,
        validators=[MinValueValidator(0)]
    )
    opening_cost = models.DecimalField(
        max_digits=14, decimal_places=2, default=0,
        validators=[MinValueValidator(0)]
    )
    selling_price = models.DecimalField(
        max_digits=14, decimal_places=2, default=0,
        validators=[MinValueValidator(0)]
    )
    reorder_level = models.DecimalField(
        max_digits=14, decimal_places=3, default=0,
        validators=[MinValueValidator(0)]
    )

    supplier = models.ForeignKey(
        Supplier,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="products"
    )

    status = models.CharField(
        max_length=10,
        choices=STATUS_CHOICES,
        default="Active"
    )

    def __str__(self):
        return f"{self.product_id} - {self.product_name}"


# --------------------------------------------------
# PURCHASE
# --------------------------------------------------

class Purchase(models.Model):
    purchase_id = models.CharField(max_length=30, primary_key=True)

    date = models.DateField()

    supplier = models.ForeignKey(
        Supplier,
        on_delete=models.PROTECT,
        related_name="purchases"
    )

    product = models.ForeignKey(
        Product,
        on_delete=models.PROTECT,
        related_name="purchases"
    )

    quantity = models.DecimalField(
        max_digits=14, decimal_places=3,
        validators=[MinValueValidator(0.001)]
    )

    unit_cost = models.DecimalField(
        max_digits=14, decimal_places=2,
        validators=[MinValueValidator(0)]
    )

    amount_paid = models.DecimalField(
        max_digits=14, decimal_places=2, default=0,
        validators=[MinValueValidator(0)]
    )

    invoice_no = models.CharField(max_length=100, blank=True)

    @property
    def total_cost(self):
        return self.quantity * self.unit_cost

    def __str__(self):
        return self.purchase_id


# --------------------------------------------------
# SALE
# --------------------------------------------------

class Sale(models.Model):
    PAYMENT_CHOICES = [
        ("Cash", "Cash"),
        ("Credit", "Credit"),
        ("Partial", "Partial"),
    ]

    sale_id = models.CharField(max_length=30, primary_key=True)

    date = models.DateField()

    customer = models.ForeignKey(
        Customer,
        on_delete=models.PROTECT,
        related_name="sales"
    )

    product = models.ForeignKey(
        Product,
        on_delete=models.PROTECT,
        related_name="sales"
    )

    quantity = models.DecimalField(
        max_digits=14, decimal_places=3,
        validators=[MinValueValidator(0.001)]
    )

    unit_price = models.DecimalField(
        max_digits=14, decimal_places=2,
        validators=[MinValueValidator(0)]
    )

    amount_paid = models.DecimalField(
        max_digits=14, decimal_places=2, default=0,
        validators=[MinValueValidator(0)]
    )

    payment_type = models.CharField(
        max_length=10,
        choices=PAYMENT_CHOICES,
        default="Cash"
    )

    @property
    def total_amount(self):
        return self.quantity * self.unit_price

    def __str__(self):
        return self.sale_id


# --------------------------------------------------
# CUSTOMER PAYMENTS
# --------------------------------------------------

class CustomerPayment(models.Model):
    METHOD_CHOICES = [
        ("Cash", "Cash"),
        ("eSewa", "eSewa"),
        ("Khalti", "Khalti"),
        ("Bank", "Bank"),
        ("Cheque", "Cheque"),
    ]

    payment_id = models.CharField(max_length=30, primary_key=True)

    date = models.DateField()

    customer = models.ForeignKey(
        Customer,
        on_delete=models.PROTECT,
        related_name="payments"
    )

    amount = models.DecimalField(
        max_digits=14, decimal_places=2,
        validators=[MinValueValidator(0.01)]
    )

    method = models.CharField(
        max_length=20,
        choices=METHOD_CHOICES
    )

    remarks = models.TextField(blank=True)

    def __str__(self):
        return self.payment_id


# --------------------------------------------------
# SUPPLIER PAYMENTS
# --------------------------------------------------

class SupplierPayment(models.Model):
    METHOD_CHOICES = [
        ("Cash", "Cash"),
        ("eSewa", "eSewa"),
        ("Khalti", "Khalti"),
        ("Bank", "Bank"),
        ("Cheque", "Cheque"),
    ]

    payment_id = models.CharField(max_length=30, primary_key=True)

    date = models.DateField()

    supplier = models.ForeignKey(
        Supplier,
        on_delete=models.PROTECT,
        related_name="payments"
    )

    amount = models.DecimalField(
        max_digits=14, decimal_places=2,
        validators=[MinValueValidator(0.01)]
    )

    method = models.CharField(
        max_length=20,
        choices=METHOD_CHOICES
    )

    remarks = models.TextField(blank=True)

    def __str__(self):
        return self.payment_id


# --------------------------------------------------
# CUSTOMER PAYMENT ALLOCATION
# --------------------------------------------------

class CustomerPaymentAllocation(models.Model):

    payment = models.ForeignKey(
        CustomerPayment,
        on_delete=models.CASCADE,
        related_name="allocations"
    )

    sale = models.ForeignKey(
        Sale,
        on_delete=models.PROTECT,
        related_name="payment_allocations"
    )

    amount = models.DecimalField(
        max_digits=14,
        decimal_places=2,
        validators=[MinValueValidator(0.01)]
    )

    class Meta:
        constraints = [
            models.UniqueConstraint(
                fields=["payment", "sale"],
                name="unique_customer_payment_sale"
            )
        ]

    def __str__(self):
        return f"{self.payment.payment_id} - {self.sale.sale_id}"

# --------------------------------------------------
# SUPPLIER PAYMENT ALLOCATION
# --------------------------------------------------

class SupplierPaymentAllocation(models.Model):

    payment = models.ForeignKey(
        SupplierPayment,
        on_delete=models.CASCADE,
        related_name="allocations"
    )

    purchase = models.ForeignKey(
        Purchase,
        on_delete=models.PROTECT,
        related_name="payment_allocations"
    )

    amount = models.DecimalField(
        max_digits=14,
        decimal_places=2,
        validators=[MinValueValidator(0.01)]
    )

    class Meta:
        constraints = [
            models.UniqueConstraint(
                fields=["payment", "purchase"],
                name="unique_supplier_payment_purchase"
            )
        ]

    def __str__(self):
        return f"{self.payment.payment_id} - {self.purchase.purchase_id}"