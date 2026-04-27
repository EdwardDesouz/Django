from django.urls import path
from .views import *



urlpatterns = [
    path("", extract_excel_data, name="extract_excel"),
]