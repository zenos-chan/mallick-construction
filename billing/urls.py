from django.urls import path

from . import views

app_name = 'billing'

urlpatterns = [
    path('', views.public_landing, name='public_home'),
    path('inquiry/', views.public_inquiry_submit, name='public_inquiry_submit'),
    path('dashboard/', views.dashboard, name='dashboard'),
    path('bills/', views.all_bills, name='all_bills'),
    path('company-settings/', views.company_settings, name='company_settings'),
    path('public-site/', views.public_site_manager, name='public_site_manager'),
    path('public-site/inquiries/<int:inquiry_id>/status/', views.inquiry_update_status, name='inquiry_update_status'),
    path('public-site/inquiries/<int:inquiry_id>/delete/', views.inquiry_delete, name='inquiry_delete'),
    path('public-site/projects/add/', views.showcase_project_add, name='showcase_project_add'),
    path('public-site/projects/<int:project_id>/delete/', views.showcase_project_delete, name='showcase_project_delete'),
    path('public-site/reviews/add/', views.client_review_add, name='client_review_add'),
    path('public-site/reviews/<int:review_id>/delete/', views.client_review_delete, name='client_review_delete'),
    path('users/', views.user_list, name='user_list'),
    path('users/<int:user_id>/toggle/', views.user_toggle_active, name='user_toggle_active'),
    # Work Sites
    path('sites/new/', views.work_site_create, name='work_site_create'),
    path('sites/<int:site_id>/', views.work_site_detail, name='work_site_detail'),
    path('sites/<int:site_id>/edit/', views.work_site_edit, name='work_site_edit'),
    path('sites/<int:site_id>/delete/', views.work_site_delete, name='work_site_delete'),
    path('sites/<int:site_id>/bills/new/', views.bill_create, name='site_bill_create'),
    # Bills
    path('api/next-bill-number/', views.next_bill_number_api, name='next_bill_number_api'),
    path('bills/new/', views.bill_create, name='bill_create'),
    path('bills/import-excel/', views.bill_import_excel, name='bill_import_excel'),
    path('bills/load-reference/', views.bill_load_reference, name='bill_load_reference'),
    path('bills/<int:bill_id>/', views.bill_detail, name='bill_detail'),
    path('bills/<int:bill_id>/edit/', views.bill_edit, name='bill_edit'),
    path('bills/<int:bill_id>/duplicate/', views.bill_duplicate, name='bill_duplicate'),
    path('bills/<int:bill_id>/delete/', views.bill_delete, name='bill_delete'),
    path('bills/<int:bill_id>/export-excel/', views.bill_export_excel, name='bill_export_excel'),
    path('bills/<int:bill_id>/print/', views.bill_print, name='bill_print'),
    path('bills/<int:bill_id>/toggle-tds/', views.bill_toggle_tds, name='bill_toggle_tds'),
    # Abstract APIs / Actions
    path('bills/<int:bill_id>/abstract/add/', views.abstract_item_add, name='abstract_item_add'),
    path('abstract-items/<int:item_id>/update/', views.abstract_item_update, name='abstract_item_update'),
    path('abstract-items/<int:item_id>/delete/', views.abstract_item_delete, name='abstract_item_delete'),
    # Measurement APIs / Actions
    path('bills/<int:bill_id>/measurement/sections/add/', views.measurement_section_add, name='measurement_section_add'),
    path('measurement-sections/<int:section_id>/update/', views.measurement_section_update, name='measurement_section_update'),
    path('measurement-sections/<int:section_id>/delete/', views.measurement_section_delete, name='measurement_section_delete'),
    path('measurement-sections/<int:section_id>/send-to-abstract/', views.measurement_section_send_to_abstract, name='measurement_section_send_to_abstract'),
    path('measurement-sections/<int:section_id>/rows/add/', views.measurement_row_add, name='measurement_row_add'),
    path('measurement-rows/<int:row_id>/update/', views.measurement_row_update, name='measurement_row_update'),
    path('measurement-rows/<int:row_id>/delete/', views.measurement_row_delete, name='measurement_row_delete'),
    # Sariya (Steel) APIs / Actions
    path('bills/<int:bill_id>/sariya/sections/add/', views.steel_section_add, name='steel_section_add'),
    path('steel-sections/<int:section_id>/update/', views.steel_section_update, name='steel_section_update'),
    path('steel-sections/<int:section_id>/delete/', views.steel_section_delete, name='steel_section_delete'),
    path('steel-sections/<int:section_id>/send-to-abstract/', views.steel_section_send_to_abstract, name='steel_section_send_to_abstract'),
    path('steel-sections/<int:section_id>/rows/add/', views.steel_row_add, name='steel_row_add'),
    path('steel-rows/<int:row_id>/update/', views.steel_row_update, name='steel_row_update'),
    path('steel-rows/<int:row_id>/delete/', views.steel_row_delete, name='steel_row_delete'),
]
