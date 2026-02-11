from django.urls import path
from .views import scheduling_view

urlpatterns = [
    path('user/scheduling', scheduling_view, name='scheduling'),
]