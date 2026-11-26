from django.contrib import admin
from django.urls import include, path

from billing.views import custom_login, first_time_setup

urlpatterns = [
    path('admin/', admin.site.urls),
    path('accounts/setup/', first_time_setup, name='first_time_setup'),
    path('accounts/login/', custom_login, name='login'),
    path('accounts/', include('django.contrib.auth.urls')),
    path('', include('billing.urls')),
]
