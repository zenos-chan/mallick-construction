# Mallick Construction — Client Showcase & R.A. Billing App

Django web application combining:
- **Public Client Website (`/`)**: Company overview, services, work experience portfolio, verified client reviews, and quote inquiry form.
- **Admin & R.A. Billing Portal (`/dashboard/`)**: Work site organization, Abstract Sheet (with SGST/CGST & optional 1% TDS), Measurement Sheet, Sariya (Bar Bending Schedule), Print/PDF, Excel `.xlsx` import/export, and Client Inquiry & Showcase management.

## Local Setup

```bash
python3 -m venv .
./bin/pip install -r requirements.txt
./bin/python manage.py migrate
./bin/python manage.py runserver
```

Run tests:

```bash
./bin/python manage.py test
```

## Deploying to Vercel (via GitHub)

1. Push this repository to GitHub.
2. Create a PostgreSQL database (for example on **Neon** or **Supabase**) — Vercel's serverless filesystem is read-only and ephemeral, so SQLite cannot persist production data there.
3. Import the GitHub repository in **Vercel -> Add New Project**.
4. Add Environment Variables in Vercel:
   - `DJANGO_SECRET_KEY` — a strong random secret string
   - `DJANGO_DEBUG` — `False`
   - `DATABASE_URL` — your PostgreSQL connection string (`postgresql://...?sslmode=require`)
   - `DJANGO_ALLOWED_HOSTS` — `.vercel.app` (plus your custom domain if any)
   - `DJANGO_CSRF_TRUSTED_ORIGINS` — `https://*.vercel.app` (plus `https://yourdomain.com` if any)
5. Run migrations once against your production `DATABASE_URL`:
   ```bash
   DATABASE_URL="postgresql://..." ./bin/python manage.py migrate
   ```
6. Visit `/accounts/setup/` on your live site to create the first Admin account.
