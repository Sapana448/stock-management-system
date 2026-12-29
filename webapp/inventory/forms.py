from django import forms
from django.forms import inlineformset_factory
from .models import (
    Purchase, Sale, Supplier, Customer,
    CustomerPayment, SupplierPayment,
    CustomerPaymentAllocation, SupplierPaymentAllocation
)


class PurchaseForm(forms.ModelForm):

    class Meta:
        model = Purchase

        fields = [
            "purchase_id",
            "date",
            "supplier",
            "product",
            "quantity",
            "unit_cost",
            "amount_paid",
            "invoice_no",
        ]

        widgets = {
            "date": forms.DateInput(attrs={"type": "date", "class": "form-control"}),
            "purchase_id": forms.TextInput(attrs={"class": "form-control"}),
            "supplier": forms.Select(attrs={"class": "form-select"}),
            "product": forms.Select(attrs={"class": "form-select"}),
            "quantity": forms.NumberInput(attrs={"class": "form-control", "min": "0.001", "step": "0.001"}),
            "unit_cost": forms.NumberInput(attrs={"class": "form-control", "min": "0", "step": "0.01"}),
            "amount_paid": forms.NumberInput(attrs={"class": "form-control", "min": "0", "step": "0.01"}),
            "invoice_no": forms.TextInput(attrs={"class": "form-control"}),
        }

    def clean(self):
        cleaned_data = super().clean()

        quantity = cleaned_data.get("quantity")
        unit_cost = cleaned_data.get("unit_cost")
        amount_paid = cleaned_data.get("amount_paid")

        if quantity is not None and unit_cost is not None and amount_paid is not None:
            total_cost = quantity * unit_cost

            if amount_paid > total_cost:
                self.add_error(
                    "amount_paid",
                    "Amount paid cannot exceed the total purchase cost."
                )

        return cleaned_data

 #New form for Sale model
class SaleForm(forms.ModelForm):
    class Meta:
        model = Sale
        fields = [
            "sale_id",
            "date",
            "customer",
            "product",
            "quantity",
            "unit_price",
            "amount_paid",
            "payment_type",
        ]

        widgets = {
            "sale_id": forms.TextInput(attrs={"class": "form-control"}),
            "date": forms.DateInput(attrs={
                "type": "date",
                "class": "form-control"
            }),
            "customer": forms.Select(attrs={"class": "form-select"}),
            "product": forms.Select(attrs={"class": "form-select"}),
            "quantity": forms.NumberInput(attrs={
                "class": "form-control",
                "min": "0.001",
                "step": "0.001"
            }),
            "unit_price": forms.NumberInput(attrs={
                "class": "form-control",
                "min": "0",
                "step": "0.01"
            }),
            "amount_paid": forms.NumberInput(attrs={
                "class": "form-control",
                "min": "0",
                "step": "0.01"
            }),
            "payment_type": forms.Select(attrs={"class": "form-select"}),
        }

    def clean(self):
        cleaned_data = super().clean()

        quantity = cleaned_data.get("quantity")
        unit_price = cleaned_data.get("unit_price")
        amount_paid = cleaned_data.get("amount_paid")
        payment_type = cleaned_data.get("payment_type")

        if quantity is not None and unit_price is not None:
            total_amount = quantity * unit_price

            if amount_paid is not None and amount_paid > total_amount:
                self.add_error(
                    "amount_paid",
                    "Amount paid cannot exceed the total sale amount."
                )

            if payment_type == "Cash" and amount_paid != total_amount:
                self.add_error(
                    "amount_paid",
                    "For cash sales, the full amount must be paid."
                )

        return cleaned_data

#supplier form

class SupplierForm(forms.ModelForm):
    class Meta:
        model = Supplier
        fields = [
            "supplier_id",
            "supplier_name",
            "phone",
            "address",
            "pan_no",
            "opening_balance",
        ]

        widgets = {
            "supplier_id": forms.TextInput(attrs={
                "class": "form-control"
            }),
            "supplier_name": forms.TextInput(attrs={
                "class": "form-control"
            }),
            "phone": forms.TextInput(attrs={
                "class": "form-control"
            }),
            "address": forms.TextInput(attrs={
                "class": "form-control"
            }),
            "pan_no": forms.TextInput(attrs={
                "class": "form-control"
            }),
            "opening_balance": forms.NumberInput(attrs={
                "class": "form-control",
                "step": "0.01"
            }),
        }

    def clean_opening_balance(self):
        balance = self.cleaned_data.get("opening_balance")

        if balance is not None and balance < 0:
            raise forms.ValidationError(
                "Opening balance cannot be negative."
            )

        return balance

#customer form

class CustomerForm(forms.ModelForm):
    class Meta:
        model = Customer
        fields = [
            "customer_id",
            "customer_name",
            "phone",
            "address",
            "pan_no",
            "credit_limit",
            "opening_balance",
        ]

        widgets = {
            "customer_id": forms.TextInput(attrs={
                "class": "form-control"
            }),
            "customer_name": forms.TextInput(attrs={
                "class": "form-control"
            }),
            "phone": forms.TextInput(attrs={
                "class": "form-control"
            }),
            "address": forms.TextInput(attrs={
                "class": "form-control"
            }),
            "pan_no": forms.TextInput(attrs={
                "class": "form-control"
            }),
            "credit_limit": forms.NumberInput(attrs={
                "class": "form-control",
                "step": "0.01"
            }),
            "opening_balance": forms.NumberInput(attrs={
                "class": "form-control",
                "step": "0.01"
            }),
        }

    def clean(self):
        cleaned_data = super().clean()

        credit_limit = cleaned_data.get("credit_limit")
        opening_balance = cleaned_data.get("opening_balance")

        if credit_limit is not None and credit_limit < 0:
            self.add_error(
                "credit_limit",
                "Credit limit cannot be negative."
            )

        if opening_balance is not None and opening_balance < 0:
            self.add_error(
                "opening_balance",
                "Opening balance cannot be negative."
            )

        return cleaned_data

class CustomerPaymentForm(forms.ModelForm):

    class Meta:
        model = CustomerPayment
        fields = [
            "payment_id",
            "date",
            "customer",
            "amount",
            "method",
            "remarks"
        ]

        widgets = {
            "payment_id": forms.TextInput(attrs={
                "class": "form-control"
            }),
            "date": forms.DateInput(attrs={
                "type": "date",
                "class": "form-control"
            }),
            "customer": forms.Select(attrs={
                "class": "form-select"
            }),
            "amount": forms.NumberInput(attrs={
                "class": "form-control",
                "step": "0.01",
                "min": "0.01"
            }),
            "method": forms.Select(attrs={
                "class": "form-select"
            }),
            "remarks": forms.Textarea(attrs={
                "class": "form-control",
                "rows": 3
            }),
        }

class SupplierPaymentForm(forms.ModelForm):

    class Meta:
        model = SupplierPayment
        fields = [
            "payment_id",
            "date",
            "supplier",
            "amount",
            "method",
            "remarks"
        ]

        widgets = {
            "payment_id": forms.TextInput(attrs={
                "class": "form-control"
            }),
            "date": forms.DateInput(attrs={
                "type": "date",
                "class": "form-control"
            }),
            "supplier": forms.Select(attrs={
                "class": "form-select"
            }),
            "amount": forms.NumberInput(attrs={
                "class": "form-control",
                "step": "0.01",
                "min": "0.01"
            }),
            "method": forms.Select(attrs={
                "class": "form-select"
            }),
            "remarks": forms.Textarea(attrs={
                "class": "form-control",
                "rows": 3
            }),
        }

# Customer invoice allocation form
class CustomerPaymentAllocationForm(forms.ModelForm):

    class Meta:
        model = CustomerPaymentAllocation
        fields = ["sale", "amount"]

        widgets = {
            "sale": forms.Select(attrs={
                "class": "form-select"
            }),
            "amount": forms.NumberInput(attrs={
                "class": "form-control",
                "step": "0.01",
                "min": "0.01"
            }),
        }

# Supplier invoice allocation form
class SupplierPaymentAllocationForm(forms.ModelForm):

    class Meta:
        model = SupplierPaymentAllocation
        fields = ["purchase", "amount"]

        widgets = {
            "purchase": forms.Select(attrs={
                "class": "form-select"
            }),
            "amount": forms.NumberInput(attrs={
                "class": "form-control",
                "step": "0.01",
                "min": "0.01"
            }),
        }

CustomerPaymentAllocationFormSet = inlineformset_factory(
    CustomerPayment,
    CustomerPaymentAllocation,
    form=CustomerPaymentAllocationForm,
    extra=3,
    can_delete=True
)

SupplierPaymentAllocationFormSet = inlineformset_factory(
    SupplierPayment,
    SupplierPaymentAllocation,
    form=SupplierPaymentAllocationForm,
    extra=3,
    can_delete=True
)