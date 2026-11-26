from django.db import migrations


def seed_public_showcase(apps, schema_editor):
    ShowcaseProject = apps.get_model('billing', 'ShowcaseProject')
    ClientReview = apps.get_model('billing', 'ClientReview')

    if not ShowcaseProject.objects.exists():
        ShowcaseProject.objects.bulk_create([
            ShowcaseProject(
                title='Building C-76 Commercial RCC & Steel Structure',
                client_name='Aquaplast',
                location='Raipur, Chhattisgarh',
                category='COMMERCIAL',
                completion_year='2026',
                area_or_scope='Multi-floor RCC + 28.3 MT Steel',
                summary=(
                    'Complete RCC framework, slab casting, lift & cutout detailing, and precision bar bending '
                    'execution across ground and upper floors with transparent R.A. measurement billing.'
                ),
                image_filename='billing/images/project-commercial.jpg',
                is_featured=True,
                display_order=1,
            ),
            ShowcaseProject(
                title='Industrial Facility & Structural Shed Works',
                client_name='CDL Kumhari Plant',
                location='Kumhari, Durg–Raipur Corridor',
                category='INDUSTRIAL',
                completion_year='2026',
                area_or_scope='Heavy Foundation & Industrial Civil',
                summary=(
                    'Heavy-duty reinforced concrete foundations, industrial flooring, plinth beams, and '
                    'high-load structural column execution delivered to strict industrial tolerances.'
                ),
                image_filename='billing/images/project-industrial.jpg',
                is_featured=True,
                display_order=2,
            ),
            ShowcaseProject(
                title='Utopia Commercial & Utility Block',
                client_name='Aquaplast Group',
                location='Mana / Raipur, Chhattisgarh',
                category='INFRASTRUCTURE',
                completion_year='2025',
                area_or_scope='Turnkey Civil, Brickwork & Finishing',
                summary=(
                    'End-to-end civil construction including footing excavation, tie-beam reinforcement, '
                    'brick masonry, plastering, and site utility infrastructure on schedule.'
                ),
                image_filename='billing/images/hero-construction.jpg',
                is_featured=True,
                display_order=3,
            ),
        ])

    if not ClientReview.objects.exists():
        ClientReview.objects.bulk_create([
            ClientReview(
                client_name='Rajesh Agrawal',
                company_or_role='Project Director, Aquaplast',
                project_name='Building C-76 Commercial RCC',
                rating=5,
                quote=(
                    'Mallick Construction delivered our multi-floor RCC and steel structure with remarkable '
                    'accuracy. Every R.A. bill came with clear measurement sheets and bar-bending schedules, '
                    'so audits and approvals were effortless.'
                ),
                is_published=True,
                display_order=1,
            ),
            ClientReview(
                client_name='Sandeep Deshmukh',
                company_or_role='Operations Head, CDL Kumhari',
                project_name='Kumhari Industrial Civil Works',
                rating=5,
                quote=(
                    'Their site supervision and steel reinforcement discipline stand out. Deadlines were met '
                    'without compromising concrete curing or structural quality.'
                ),
                is_published=True,
                display_order=2,
            ),
            ClientReview(
                client_name='Vikram Verma',
                company_or_role='Managing Partner, Raipur Logistics Park',
                project_name='Warehouse & Compound Development',
                rating=5,
                quote=(
                    'Professional engineering team from foundation layout to final handover. Transparent pricing, '
                    'zero hidden surprises, and dependable communication throughout.'
                ),
                is_published=True,
                display_order=3,
            ),
        ])


class Migration(migrations.Migration):

    dependencies = [
        ('billing', '0006_clientinquiry_clientreview_showcaseproject_and_more'),
    ]

    operations = [
        migrations.RunPython(seed_public_showcase, migrations.RunPython.noop),
    ]
