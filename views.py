from django.shortcuts import render
from rest_framework.decorators import api_view,permission_classes
from rest_framework.response import Response
from django.views.decorators.csrf import csrf_exempt,ensure_csrf_cookie,csrf_protect
from rest_framework.permissions import IsAuthenticated,AllowAny,IsAdminUser
from django.http import JsonResponse,HttpResponse
import xmlrpc.client,erppeek,json,mimetypes,os
from django.utils import timezone
import base64,hashlib,pytz
import datetime as dt
from django.db import connection
from hrms import settings
from decimal import Decimal, DecimalException, InvalidOperation
from resume_api.views import create_masked_pdf, create_masked_docx , ResumeProcessAPIView
from django.contrib.auth import authenticate, login
from django.core.cache import cache

razorpay_api_key = settings.razorpay_api_key
razorpay_secret_key = settings.razorpay_secret_key

META_ACCESS_TOKEN = settings.META_ACCESS_TOKEN
PHONE_NUMBER_ID = settings.PHONE_NUMBER_ID

odoo_conf = settings.ODOO
odoo_url = odoo_conf["url"]
odoo_db = odoo_conf["db"]
odoo_username = odoo_conf["username"]
odoo_password = odoo_conf["password"]

django_url = settings.django_url

enable_security=settings.ENABLE_SECURITY
from django.middleware.csrf import get_token
PAYU_REFUND_CALLBACK_URL = f'{django_url}/api/payu/refund/callback/'

@ensure_csrf_cookie
def get_csrf(request):
    token = get_token(request)
    response = JsonResponse({'csrf': 'token set'})
    response['X-CSRFToken'] = token  # 👈 pass token via header
    return response


@api_view(['GET'])
@permission_classes([IsAuthenticated])
def isAuthenticate(request):
    if not enable_security:
        return JsonResponse({
            "is_authenticated": True
        })
    return JsonResponse({
        "is_authenticated": request.user.is_authenticated
    })


@csrf_protect
@api_view(['POST'])
@permission_classes([AllowAny])
def api_session_login(request):
    data = request.data
    username = data.get('username')
    password = data.get('password')
    print("Received login data:", data)  # Debug print

    try:
        user = authenticate(request, username='admin', password='admin123')
        print("Authenticated user:", user)  # Debug print
        if user:
            login(request, user)  # Creates session
            return JsonResponse({"message": "Login successful"})
        return JsonResponse({"error": "Invalid credentials"}, status=401)
    except Exception as e:
        return JsonResponse({"error": str(e)}, status=500)


# If you use Simple JWT for token generation
try:
    from rest_framework_simplejwt.tokens import RefreshToken
except Exception:
    RefreshToken = None


def _form_get(request, key):
    """Multipart: fields may be on request.POST or request.data (DRF)."""
    v = request.POST.get(key)
    if v is not None and str(v).strip() != "":
        return v
    data = getattr(request, "data", None)
    if data is not None:
        try:
            v = data.get(key)
        except Exception:
            v = None
        if v is not None and str(v).strip() != "":
            return v
    return None


def _parse_job_id_from_post(request):
    """Read job post id from common form field names."""
    for key in ("job_id", "job_post_id", "jobId"):
        v = _form_get(request, key)
        if v is not None:
            try:
                return int(str(v).strip())
            except (TypeError, ValueError):
                return None
    return None


def _parse_job_role_ids_from_post(request):
    """
    Parse selected job role id(s) from POST.
    Supports the same JSON array as submitJobSeekerDetailedApplicationAPI (`job_role_ids`),
    plus single `job_role_id` / `role_id` (int or comma-separated).
    """
    # 1) JSON array string: job_role_ids — e.g. "[1,2]" or "[3]"
    raw = _form_get(request, "job_role_ids")
    if raw is not None and not (isinstance(raw, str) and str(raw).strip() == ""):
        try:
            if isinstance(raw, list):
                data = raw
            elif isinstance(raw, str):
                data = json.loads(raw)
            else:
                data = None
            if isinstance(data, list):
                out = []
                for x in data:
                    if x is None or str(x).strip() == "":
                        continue
                    out.append(int(x))
                return out
        except (ValueError, TypeError, json.JSONDecodeError):
            pass

    # 2) job_role_id or role_id — single number, comma list, or JSON array string
    raw = _form_get(request, "job_role_id") or _form_get(request, "role_id")
    if raw is None or str(raw).strip() == "":
        return []
    raw = str(raw).strip()
    if raw.startswith("["):
        try:
            data = json.loads(raw)
            if isinstance(data, list):
                return [int(x) for x in data if x is not None and str(x).strip() != ""]
        except (ValueError, TypeError, json.JSONDecodeError):
            return []
    if "," in raw:
        return [int(x.strip()) for x in raw.split(",") if x.strip()]
    try:
        return [int(raw)]
    except ValueError:
        return []
    

#===================================================================================#
#===================This is used in the register_employee_user======================#
#===================================================================================#
def _trigger_resume_extraction(
    bm_code, applicant_id, temp_resume_path,
    original_filename, mime_type, candidate_name,
    skip_masking=False   # <-- ADD THIS
):
    """
    Internal function that replicates what ResumeProcessAPIView does,
    but:
      - Uses an already-saved temp resume file (no Drive download)
      - Skips name and phone extraction (already stored)
      - Updates the existing hr_applicant record (no new INSERT)
      - Still performs masking and stores masked resume in ir_attachment
    """
    import os, re, base64, tempfile
    from django.db import connections
    from datetime import datetime

    # Import all extraction helpers from resume_api
    # Adjust the import path to match your project structure
    from resume_api.views import (
        extract_text_from_pdf,
        extract_text_using_ocr,
        extract_text_from_docx,
        extract_text_from_doc,
        normalize_text,
        extract_email,
        extract_address,
        extract_dob,
        calculate_age_from_dob,
        extract_qualification,
        extract_location,
        extract_district,
        extract_state,
        extract_country,
        extract_city,
        extract_linkedin_url,
        extract_key_skills,
        extract_preferred_job_location,
        extract_experience,
        extract_experience_info,
        extract_expected_salary,
        convert_salary_to_number,
        extract_applicant_image_from_resume,
        create_masked_pdf,
        create_masked_docx,
    )

    temp_path = temp_resume_path

    # ── 1. Detect actual file type from magic bytes ───────────────────────
    actual_is_pdf = False
    actual_is_docx = False
    try:
        with open(temp_path, 'rb') as _f:
            magic = _f.read(4)
        if magic == b'PK\x03\x04':
            actual_is_docx = True
        elif magic[:4] == b'%PDF':
            actual_is_pdf = True
    except Exception:
        pass

    effective_is_pdf = (mime_type == "application/pdf") or actual_is_pdf
    effective_is_docx = (
        mime_type == "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        and actual_is_docx
    )

    # ── 2. Extract text ───────────────────────────────────────────────────
    text = ""
    if effective_is_pdf:
        text = extract_text_from_pdf(temp_path)
        if not text:
            text = extract_text_using_ocr(temp_path)
    elif effective_is_docx:
        text = extract_text_from_docx(temp_path)
    elif mime_type == "application/msword":
        text = extract_text_from_doc(temp_path)

    text = normalize_text(text)

    # ── 3. Extract all fields EXCEPT name and phone ───────────────────────
    email           = extract_email(text)
    address         = extract_address(text)
    date_of_birth   = extract_dob(text)
    age             = calculate_age_from_dob(date_of_birth)
    qualification   = extract_qualification(text)
    location        = extract_location(text)
    linkedin_url    = extract_linkedin_url(text)
    district        = extract_district(text=text, address=address, location=location)
    state           = extract_state(text=text, address=address, location=location)
    country         = extract_country(
                          text=text, address=address, location=location,
                          state=state, district=district
                      )
    city            = extract_city(
                          text=text, address=address, location=location,
                          state=state, district=district
                      )
    key_skills              = extract_key_skills(text)
    preferred_job_location  = extract_preferred_job_location(text)
    experience              = extract_experience(text)
    expected_salary         = extract_expected_salary(text)
    expected_salary_numeric = convert_salary_to_number(expected_salary)
    applicant_image_b64     = extract_applicant_image_from_resume(
                                  file_path=temp_path,
                                  mime_type=mime_type,
                                  actual_is_pdf=actual_is_pdf
                              )

    # ── 4. Update hr_applicant with extracted data ────────────────────────
    with connections['default'].cursor() as cursor:
        now = datetime.utcnow()

        cursor.execute(
            """
            UPDATE hr_applicant SET
                email_from              = COALESCE(email_from, %s),
                address                 = %s,
                date_of_birth           = %s,
                age                     = %s,
                qualification           = %s,
                location                = %s,
                linkedin_url            = %s,
                district                = %s,
                state                   = %s,
                country                 = %s,
                city                    = %s,
                key_skills              = %s,
                preferred_job_location  = %s,
                salary_expected         = %s,
                experience              = %s,
                applicant_image         = %s,
                write_date              = %s
            WHERE id = %s;
            """,
            (
                email,
                address if address != "Address not found" else None,
                date_of_birth,
                age,
                qualification,
                location,
                linkedin_url,
                district,
                state,
                country,
                city,
                key_skills,
                preferred_job_location,
                expected_salary_numeric,
                experience,
                applicant_image_b64,
                now,
                int(bm_code),   # applicant_id
            )
        )

       # ── 5. Masking ────────────────────────────────────────────────────
        if skip_masking:
            import logging
            logging.getLogger(__name__).info(
                "Masked resume already exists for bm_code=%s — skipping masking.", bm_code
            )
        else:
            masked_path = None
            masked_filename = None
            masked_mimetype = None
            original_name_without_ext = os.path.splitext(original_filename)[0]

            try:
                if effective_is_pdf or actual_is_pdf:
                    masked_path = create_masked_pdf(
                        original_pdf_path=temp_path,
                        candidate_name=candidate_name,
                        bm_code=bm_code
                    )
                    masked_filename = f"{original_name_without_ext}_MASKED.{bm_code}.pdf"
                    masked_mimetype = "application/pdf"

                elif effective_is_docx:
                    masked_path = create_masked_docx(
                        original_docx_path=temp_path,
                        candidate_name=candidate_name,
                        bm_code=bm_code
                    )
                    masked_filename = f"{original_name_without_ext}_MASKED.{bm_code}.docx"
                    masked_mimetype = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

                if masked_path and os.path.exists(masked_path):
                    with open(masked_path, 'rb') as f_masked:
                        masked_bytes = f_masked.read()
                    encoded_masked = base64.b64encode(masked_bytes)

                    masked_display_name = f"{candidate_name}_Masked_{bm_code}"
                    now_masked = datetime.utcnow()

                    cursor.execute(
                        """
                        INSERT INTO ir_attachment
                        (name, datas_fname, res_model, res_id, type, mimetype,
                         db_datas, create_date, write_date)
                        VALUES (%s, %s, %s, %s, 'binary', %s, %s, %s, %s);
                        """,
                        (
                            masked_display_name,
                            masked_filename,
                            'hr.applicant',
                            int(bm_code),
                            masked_mimetype,
                            encoded_masked,
                            now_masked,
                            now_masked
                        )
                    )

            except Exception as mask_err:
                import logging
                logging.getLogger(__name__).warning(
                    "Masking failed for bm_code=%s: %s", bm_code, mask_err
                )
            finally:
                if masked_path and os.path.exists(masked_path):
                    try:
                        os.unlink(masked_path)
                    except Exception:
                        pass


@api_view(['POST'])
def register_employee_user(request):
    try:
        import tempfile, os, uuid
        from django.db import connections  # <-- ADD HERE at top
        from datetime import datetime      # <-- ADD HERE at top

        name = request.data.get("name")
        phone_no = request.data.get("phone_no")
        email = request.data.get("email",'')
        location = request.data.get("location",'')
        company_id = request.data.get("company_id",'')
        selected_time = request.data.get("selectedTime",'')
        selected_date = request.data.get("selectedDate",'')
        job_id = request.data.get("job_id",'')
        image_file = request.FILES.get('image') if 'image' in request.FILES else ''
        binary_data = False
        datas_fname = ''
        if image_file:
            binary_data = base64.b64encode(image_file.read()).decode('ascii')
            datas_fname = image_file.name

        resume_file = request.FILES.get('resume') if 'resume' in request.FILES else None

        if not name or not phone_no:
            return JsonResponse({"status": "failure", "message": "Name, phone_no are required"},
                                status=400)
        
        if not resume_file:
            return JsonResponse(
                {"status": "failure", "message": "Resume file is required"},
                status=400
            )

        # authenticate
        common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")
        uid = common.authenticate(odoo_db, odoo_username, odoo_password, {})

        if not uid:
            return JsonResponse({"status": "error", "message": "Odoo Authentication Failed"}, status=500)
        models = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/object")

        portal_group = models.execute_kw(
            odoo_db, uid, odoo_password,
            'ir.model.data', 'xmlid_to_res_id',
            ['base.group_portal']
        )
        job_seeker_group = models.execute_kw(
            odoo_db, uid, odoo_password,
            'ir.model.data', 'xmlid_to_res_id',
            ['job_seekers.group_job_seeker']
        )

        

        # ===== 1. Check user exist =====
        existing = models.execute_kw(odoo_db, uid, odoo_password, 'res.users', 'search',
                                     [[('login', '=', phone_no.lower())]])

        if existing:
            return JsonResponse({"status": "error", "message": "User already exists"}, status=409)
        password = str(name) + '@123'
        user_vals = {
            "name": name,
            "login": phone_no.lower(),
            "password": password,
            # "company_id": 1,
            # "company_ids": [(4, 1)],
            'image': binary_data,
            'groups_id': [(6, 0, [portal_group, job_seeker_group])]  
        }
        if company_id:
            user_vals['company_id'] = int(company_id)
            user_vals['company_ids'] = [(4,int(company_id))]

        try:
            user_id = models.execute_kw(odoo_db, uid, odoo_password,'res.users', 'create',[user_vals])

            try:
                base_employee = get_group('base.group_user',models,uid)
                hr_officer = get_group('hr.group_hr_user',models,uid)
                hr_manager = get_group('hr.group_hr_manager',models,uid)
                hr_equip = get_group('maintenance.group_equipment_manager',models,uid)
              


                # ADD Internal User
                if base_employee:
                    models.execute_kw(
                        odoo_db, uid, odoo_password,
                        'res.groups', 'write',
                        [[base_employee], {'users': [(4, user_id)]}]
                    )

                # REMOVE HR Officer
                if hr_officer:
                    models.execute_kw(
                        odoo_db, uid, odoo_password,
                        'res.groups', 'write',
                        [[hr_officer], {'users': [(3, user_id)]}]
                    )

                # REMOVE HR Manager
                if hr_manager:
                    models.execute_kw(
                        odoo_db, uid, odoo_password,
                        'res.groups', 'write',
                        [[hr_manager], {'users': [(3, user_id)]}]
                    )

                # REMOVE Equipment Manager
                if hr_equip:
                    models.execute_kw(
                        odoo_db, uid, odoo_password,
                        'res.groups', 'write',
                        [[hr_equip], {'users': [(3, user_id)]}]
                    )

              

                print("User added to group successfully")
            except Exception:
                pass
        except Exception as e:
            return JsonResponse({
                "status": "error",
                "message": f"Failed to create user: {str(e)}"
            }, status=500)

        # ===== 3. Create hr_applicant + store resume =====

        # ── Step 1: Save uploaded resume to a temp file ──────────────────
       
        resume_filename = resume_file.name
        file_ext = os.path.splitext(resume_filename)[1].lower()

        temp_dir = tempfile.gettempdir()
        temp_filename = os.path.join(temp_dir, f"resume_{uuid.uuid4().hex}{file_ext}")
        with open(temp_filename, 'wb') as f:
            for chunk in resume_file.chunks():
                f.write(chunk)

        mime_map = {
            '.pdf':  'application/pdf',
            '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            '.doc':  'application/msword',
        }
        mime_type = mime_map.get(file_ext, 'application/octet-stream')

        # ── Step 2: Create hr_applicant + res_partner + ir_attachment ────
      

        applicant_id = None
        bm_code = None

        with connections['default'].cursor() as cursor:
            cursor.execute(
                "SELECT id FROM hr_recruitment_stage WHERE name = 'Applied' LIMIT 1;"
            )
            stage_row = cursor.fetchone()
            now = timezone.now()
            stage_id = None

            if not stage_row:
                now = timezone.now()
                cursor.execute(
                    """
                    INSERT INTO hr_recruitment_stage (name, create_date, write_date)
                    VALUES (%s, %s, %s)
                    RETURNING id
                    """,
                    ["Applied", now, now],
                )
                stage_id = cursor.fetchone()[0]
            else:
                stage_id = stage_row[0]

            applied_stage_id = stage_id if stage_id else None
            company = company_id if company_id else None

            now = datetime.utcnow()

            cursor.execute(
                """
                INSERT INTO hr_applicant
                (name, partner_name, partner_phone, email_from,
                 active, stage_id, create_date, write_date,company_id)
                VALUES (%s, %s, %s, %s, TRUE, %s, %s, %s, %s)
                RETURNING id;
                """,
                (name, name, phone_no, email or None, applied_stage_id, now, now,company)
            )
            applicant_id = cursor.fetchone()[0]

            bm_code = str(applicant_id)
            cursor.execute(
                "UPDATE hr_applicant SET bm_code = %s WHERE id = %s;",
                [bm_code, applicant_id]
            )

            # Get the partner_id that Odoo auto-created when user was created via XML-RPC
            cursor.execute(
                "SELECT partner_id FROM res_users WHERE id = %s;",
                [user_id]
            )
            partner_row = cursor.fetchone()
            partner_id = partner_row[0] if partner_row else None

            if partner_id:
                # Update the existing auto-created partner → set is_job_seeker=True and phone
                cursor.execute(
                    """
                    UPDATE res_partner
                    SET phone = %s,
                        email = %s,
                        is_job_seeker = True,
                        user_id = %s,
                        write_date = %s
                    WHERE id = %s;
                    """,
                    (phone_no, email or None, user_id,now, partner_id)
                )
            else:
                # Fallback only if partner not found
                cursor.execute(
                    """
                    INSERT INTO res_partner
                    (name, display_name, phone, email, is_job_seeker, active, create_date, write_date)
                    VALUES (%s, %s, %s, %s, True, true, %s, %s)
                    RETURNING id;
                    """,
                    (name, name, phone_no, email or None, now, now)
                )
                partner_id = cursor.fetchone()[0]

            cursor.execute(
                "UPDATE hr_applicant SET partner_id = %s WHERE id = %s;",
                [partner_id, applicant_id]
            )
            if job_id and job_id != 'null' :
                cursor.execute("""select job_role_id, job_fair_id from hr_job where id=%s""",[job_id])
                job_details = cursor.fetchone()

                if job_details:
                    applied_job_id = models.execute_kw(odoo_db, uid, odoo_password,
                        'applied.jobs',  # replace with actual model name
                        'create',
                        [{
                            'applicant_id': applicant_id,
                            'job_id': job_id,
                            'job_role_id': job_details[0],
                            'stage_id': applied_stage_id,
                            'job_fair_id': job_details[1] if job_details[1] else False,
                        }]
                    )

            if selected_date and selected_date != 'null' and selected_time and selected_time != 'null':

                start_hour, end_hour = selected_time.split("-")

                start_dt = datetime.strptime(
                    f"{selected_date} {start_hour}:00",
                    "%d-%m-%Y %H:%M"
                )

                end_dt = datetime.strptime(
                    f"{selected_date} {end_hour}:00",
                    "%d-%m-%Y %H:%M"
                )
                start_dt_utc = start_dt - timedelta(hours=5, minutes=30)
                end_dt_utc = end_dt - timedelta(hours=5, minutes=30)
                event_id = models.execute_kw(odoo_db, uid, odoo_password,
                    'calendar.event',
                    'create',
                    [{
                        'name': f'Applicant ID: {applicant_id}({name}),Job Post: {job_id}',
                        'preferred_datetime_status': 'Not Accepted',
                        'job_post_id': job_id,
                        'start': start_dt_utc.strftime('%Y-%m-%d %H:%M:%S'),
                        'stop': end_dt_utc.strftime('%Y-%m-%d %H:%M:%S'),
                        'partner_ids': [(6, 0, [partner_id])]
                    }]
                )

            with open(temp_filename, 'rb') as f:
                file_bytes = f.read()
            encoded_file = base64.b64encode(file_bytes)

            original_display_name = f"{name}_Original_Resume_{bm_code}"
            cursor.execute(
                """
                INSERT INTO ir_attachment
                (name, datas_fname, res_model, res_id, type, mimetype,
                 db_datas, create_date, write_date)
                VALUES (%s, %s, %s, %s, 'binary', %s, %s, %s, %s);
                """,
                (
                    original_display_name,
                    resume_filename,
                    'hr.applicant',
                    applicant_id,
                    mime_type,
                    encoded_file,
                    now,
                    now
                )
            )

        # ── Step 5: Trigger resume extraction ────────────────────────────
        try:
            _trigger_resume_extraction(
                bm_code=bm_code,
                applicant_id=applicant_id,
                temp_resume_path=temp_filename,
                original_filename=resume_filename,
                mime_type=mime_type,
                candidate_name=name,
            )
        except Exception as extraction_err:
            import logging
            logging.getLogger(__name__).warning(
                "Resume extraction failed for bm_code=%s: %s", bm_code, extraction_err
            )
        finally:
            if os.path.exists(temp_filename):
                os.unlink(temp_filename)

        return JsonResponse({
            "status": "success",
            "message": "Application Submitted Successfully",
            "user_id": user_id,
            "password": password,
            "email": email,
            "phone_no": phone_no,
            "applicant_id": applicant_id,
           
        })#status=200)


    except Exception as e:
        print("create_employee error:", e)
        return JsonResponse({"status": "failure", "message": str(e)}, status=500)
    


def get_group(xml_id,models,uid):
    try:
        module, name = xml_id.split('.')
        data_id = models.execute_kw(
            odoo_db, uid, odoo_password,
            'ir.model.data', 'search_read',
            [[('module', '=', module), ('name', '=', name)]],
            {'fields': ['res_id'], 'limit': 1}
        )
        return data_id[0]['res_id'] if data_id else False
    except Exception:
        return False
		
		

@api_view(['POST'])
def register_manager_user(request):
    try:
        name = request.data.get("name")
        email = request.data.get("email",'')
        phone_no = request.data.get("phone_no")
        company_name = request.data.get("company_name")
        project_site_location = request.data.get("project_site",'')

        if not name or not phone_no or not company_name:
            return JsonResponse({"status": "failure", "message": "Name, phone_no,company_name are required"},
                                status=400)

        # authenticate
        common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")
        uid = common.authenticate(odoo_db, odoo_username, odoo_password, {})
        if not uid:
            return JsonResponse({"status": "error", "message": "Odoo Authentication Failed"}, status=500)

        models = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/object")

        # ===== 1. Check user exist =====
        existing = models.execute_kw(odoo_db, uid, odoo_password, 'res.users', 'search',
                                     [[('login', '=', phone_no.lower())]],{'limit': 1})
        if existing:
            return JsonResponse({"status": "error", "message": "User already exists"}, status=409)

        company_vals = {"name": company_name,"email": email, "phone": phone_no,}
        company_id = None
        password = str(name) + '@123'
        company_name_clean = company_name.strip()
        
        try:
            c_existing = models.execute_kw(odoo_db, uid, odoo_password, 'res.company', 'search',[[('name', 'ilike', company_name_clean)]],{'limit': 1})
            company_id =c_existing[0] if c_existing else models.execute_kw(odoo_db, uid, odoo_password,'res.company', 'create',[company_vals])
            user_vals = {
                "name": name,
                "login": phone_no,
                "phone":phone_no,
                "email":email if email else False,
                "street":project_site_location if project_site_location else False,
                "password": password,
                "company_id": company_id,  # HARD CODED
                "company_ids": [(4, company_id)]
		    }
            user_id = models.execute_kw(odoo_db, uid, odoo_password,'res.users', 'create',[user_vals])
            # ── Set Recruitment role as Job Seeker (selection field) ──
            # models.execute_kw(
            #     odoo_db, uid, odoo_password,
            #     'res.users', 'write',
            #     [[user_id], {'sel_groups_24_14_15': 24}]  # 24 = Job Seeker
            # )

            try:
                recruitment_officer = get_group('hr_recruitment.group_hr_recruitment_user',models,uid)
                recruitment_manager = get_group('hr_recruitment.group_hr_recruitment_manager',models,uid)

                # REMOVE Recruitment Officer
                if recruitment_officer:
                    models.execute_kw(
                        odoo_db, uid, odoo_password,
                        'res.groups', 'write',
                        [[recruitment_officer], {'users': [(3, user_id)]}]
                    )

                # REMOVE Recruitment Manager
                if recruitment_manager:
                    models.execute_kw(
                        odoo_db, uid, odoo_password,
                        'res.groups', 'write',
                        [[recruitment_manager], {'users': [(4, user_id)]}]
                    )

                print("User added to group successfully")

                user_data = models.execute_kw(
                    odoo_db, uid, odoo_password,
                    'res.users', 'search_read',
                    [[('id', '=', user_id)]],
                    {'fields': ['partner_id'], 'limit': 1}
                )

                partner_id = user_data[0]['partner_id'][0]
                print(partner_id)

                manager_vals = {
                    "partner_id": partner_id,'user_id':user_id,
                    "company_type": 'current',"company_id":company_id
                }
                manager_id = models.execute_kw(odoo_db, uid, odoo_password, 'recruitment.manager', 'create', [manager_vals])
            except Exception as e:
                print(e)
                pass
        except Exception as e:
            return JsonResponse({
                "status": "error",
                "message": f"Failed to create user: {str(e)}"
            }, status=500)

        return JsonResponse({
            "status": "success",
            "message": "Employer created successfully!",
            "user_id": user_id,'password':password,'phone_no':phone_no
        }) #status=200)


    except Exception as e:
        print("create_employer error:", e)
        return JsonResponse({"status": "failure", "message": str(e)}, status=500)



@api_view(['POST'])
def update_employee(request):
    try:
        user_id = request.data.get("user_id")
        employee_id = request.data.get("employee_id")
        image_file = request.FILES.get("image")

        if not image_file:
            return Response({"error": "Image required"}, status=400)

        # Convert image to base64
        image_base64 = base64.b64encode(image_file.read()).decode('utf-8')

        common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")
        uid = common.authenticate(odoo_db, odoo_username, odoo_password, {})
        if not uid:
            return JsonResponse({"status": "error", "message": "Odoo Authentication Failed"}, status=500)

        models = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/object")

        if employee_id:
            # Update employee image
            models.execute_kw(
                odoo_db, uid, odoo_password,
                'hr.employee', 'write',
                [[int(employee_id)], {'image': image_base64}]
            )
        if user_id:
            models.execute_kw(
                odoo_db, uid, odoo_password,
                'res.users', 'write',
                [[int(user_id)], {'image': image_base64}]
            )

        return Response({"message": "updated successfully"})
    except Exception as e:
        print("create_employer error:", e)
        return JsonResponse({"status": "failure", "message": str(e)}, status=500)


@api_view(['GET'])
def getMazdoorEmpoyerProfile(request):
    user_id = request.GET.get('user_id')
    with connection.cursor() as cursor:
        query = """select A.id as user_id,B.name as user_name,E.name as role,
                E.id as role_id,B.phone,B.email,A.login as login_user_id,G.id as company_id,
                G.name as company_name
            from res_users A
            left join res_partner B on A.partner_id=B.id
            left join res_groups_users_rel D on A.id=D.uid
            left join res_groups E on E.id=D.gid
            JOIN ir_module_category H ON H.id = E.category_id 
            left join res_company G on G.id=A.company_id 
            where  H.name='Recruitment' and E.name='Manager' and A.id=%s """
        cursor.execute(query,[user_id])
        columns = [column[0] for column in cursor.description]
        mycheck = [dict(zip(columns, row)) for row in cursor.fetchall()]
        return Response(mycheck)


@api_view(['GET'])
def getAllMazdoorEmpoyerProfiles(request):
    with connection.cursor() as cursor:
        query = """select A.id as user_id,B.name as user_name,E.name as role,
                E.id as role_id,B.phone,B.email,A.login as login_user_id,G.id as company_id,
                G.name as company_name
            from res_users A
            left join res_partner B on A.partner_id=B.id
            left join res_groups_users_rel D on A.id=D.uid
            left join res_groups E on E.id=D.gid
            JOIN ir_module_category H ON H.id = E.category_id 
            left join res_company G on G.id=A.company_id 
            where  H.name='Recruitment' and E.name='Manager' and A.active=True"""
        cursor.execute(query)
        columns = [column[0] for column in cursor.description]
        mycheck = [dict(zip(columns, row)) for row in cursor.fetchall()]
        return JsonResponse(mycheck, safe=False)

@api_view(['PUT'])
def updateMazdoorEmployerProfile(request):
    user_id = request.data.get('user_id')
    name = request.data.get('name')
    phone = request.data.get('phone') or request.data.get('phone_no')
    email = request.data.get('email')

    if not user_id:
        return Response(
            {"status": "error", "message": "user_id is required"},
            status=status.HTTP_400_BAD_REQUEST
        )

    if name is None and phone is None and email is None:
        return Response(
            {"status": "error", "message": "At least one of name, phone, or email is required to update"},
            status=status.HTTP_400_BAD_REQUEST
        )

    with connection.cursor() as cursor:
        cursor.execute(
            "SELECT partner_id FROM res_users WHERE id = %s",
            [user_id]
        )
        row = cursor.fetchone()

        if not row or not row[0]:
            return Response(
                {"status": "error", "message": "Job seeker not found"},
                status=status.HTTP_404_NOT_FOUND
            )

        partner_id = row[0]
        update_fields = []
        params = []

        if name is not None:
            update_fields.append("name = %s")
            params.append(name)
        if phone is not None:
            update_fields.append("phone = %s")
            params.append(phone)

            cursor.execute(
                    """
                    UPDATE res_users
                    SET login = %s
                    WHERE id = %s
                    """,
                    [phone, user_id]
                )
            
        if email is not None:
            update_fields.append("email = %s")
            params.append(email)

        if update_fields:
            params.append(partner_id)
            update_query = f"""
                UPDATE res_partner
                SET {', '.join(update_fields)}
                WHERE id = %s
            """
            cursor.execute(update_query, params)

        # Re-fetch using the same shape as your GET jobseeker profile query
        select_query = """select A.id as user_id,B.name as user_name,E.name as role,
                E.id as role_id,B.phone,B.email,A.login as login_user_id,G.id as company_id,
                G.name as company_name, B.id as partner_id
            from res_users A
            left join res_partner B on A.partner_id=B.id
            left join res_groups_users_rel D on A.id=D.uid
            left join res_groups E on E.id=D.gid
            JOIN ir_module_category H ON H.id = E.category_id 
            left join res_company G on G.id=A.company_id 
            where  H.name='Recruitment' and E.name='Job Seeker' and A.id=%s """
        cursor.execute(select_query, [user_id])
        columns = [column[0] for column in cursor.description]
        updated_profile = [dict(zip(columns, row)) for row in cursor.fetchall()]

    return Response({
        "status": "success",
        "message": "Profile updated successfully",
        "data": updated_profile[0] if updated_profile else None
    })
def check_jwt_token_table_exist():
    create_table_sql = """
    CREATE TABLE IF NOT EXISTS public.jwt_token_user_list (
        id serial PRIMARY KEY,
        jwt_token text,
        user_id bigint,
        user_name text,
        role_id bigint,
        role_name text,
        create_datetime timestamp without time zone
    );
    """
    with connection.cursor() as cursor:
        cursor.execute(create_table_sql)


def validate_password(input_pwd, js_format):
    try:
        split_js_format = js_format.split('$')
        # reconstruct salt string similar to original implementation
        salt_value = split_js_format[3]
        salt_string = str(salt_value.replace('.', '+')) + ('=' * (len(salt_value) % 3))
        salt_string_bytes = salt_string.encode("ascii")
        # Note: original code computed dk twice; final validation compares derived value:
        hash_algo = split_js_format[1].split('-')[1]
        dk = hashlib.pbkdf2_hmac(hash_algo, input_pwd.encode('utf-8'),
                                 salt_string_bytes, int(split_js_format[2]), dklen=64)
        base64_string = base64.b64encode(dk).decode("ascii")

        # final comparison path used in vels:
        # build salt_base64 for final derivation
        salt_string2 = str(salt_value.replace('.', '+')) + '===='
        salt_base64 = base64.b64decode(salt_string2)
        dk2 = hashlib.pbkdf2_hmac(hash_algo, input_pwd.encode('utf-8'),
                                  salt_base64, int(split_js_format[2]), dklen=64)
        base64_string2 = base64.b64encode(dk2).decode("ascii")
        # original replaced = and + to match stored format
        if split_js_format[4] == base64_string2.replace('=', '').replace('+', '.'):
            return True
        else:
            return False
    except Exception:
        return False


def user_details(user_name):
    cursor = connection.cursor()
    try:
        
        sql_super_user = """
            select A.id as user_id,B.name as user_name,E.name as role,
                E.id as role_id,B.phone,B.email,
                A.login as login_user_id,G.id as company_id,
                G.name as company_name,A.partner_id
            from res_users A
            left join res_partner B on A.partner_id=B.id
            left join res_groups_users_rel D on A.id=D.uid
            left join res_groups E on E.id=D.gid
            JOIN ir_module_category H ON H.id = E.category_id 
            left join res_company G on G.id=A.company_id 
            where lower(A.login)=lower(%s) and H.name='Administration' and E.name='Settings' and A.id=1
        """
        cursor.execute(sql_super_user, [user_name])
        data = cursor.fetchone()
        if data:
            vals = {
                'user_id': data[0],
                'user_name': data[1],
                'role': 'Superuser',
                'role_id': data[3],
                'phone': data[4],
                'email': data[5],
                'login': data[6],
                'company_id': data[7],
                'company_name': data[8],
                'partner_id': data[9],
            }
            return vals
        
        sql_employee = """
            select A.id as user_id, B.name as user_name,E.name as role,E.id as role_id,
                B.phone,B.email, A.login as login_user_id,
                F.id as company_id,F.name as company_name,G.id as employee_id,HA.id AS applicant_id
            from res_users A
            left join res_partner B on A.partner_id=B.id
            left join res_groups_users_rel D on A.id=D.uid
            left join res_groups E on E.id=D.gid
            JOIN ir_module_category H ON H.id = E.category_id
            left join res_company F on F.id=A.company_id
            LEFT JOIN resource_resource R ON R.user_id = A.id
            join hr_employee G on G.resource_id =R.id
            LEFT JOIN hr_applicant HA ON HA.partner_id = B.id
            where lower(A.login)=lower(%s)  and E.name='Employee' and H.name='Employees'
        """
        cursor.execute(sql_employee, [user_name])
        data = cursor.fetchone()
        if data:
            vals = {
                'user_id': data[0],
                'user_name': data[1],
                'role': data[2],
                'role_id': data[3],
                'phone': data[4],
                'email': data[5],
                'login': data[6],
                'company_id': data[7],
                'company_name': data[8],
                'employee_id': data[9],
                'applicant_id': data[10] 
            }
            return vals

        cursor.execute("""
            ALTER TABLE res_users
            ADD COLUMN IF NOT EXISTS terms_conditions_status VARCHAR(50) DEFAULT 'pending';
        """)

        sql_admin = """
                    select A.id as user_id,B.name as user_name,E.name as role,
                        E.id as role_id,B.phone,B.email,
                        A.login as login_user_id,G.id as company_id,
                        G.name as company_name,RA.id as admin_profile_id,
                        A.terms_conditions_status
                    from res_users A
                    left join res_partner B on A.partner_id=B.id
                    left join res_groups_users_rel D on A.id=D.uid
                    left join res_groups E on E.id=D.gid
                    JOIN ir_module_category H ON H.id = E.category_id 
                    left join res_company G on G.id=A.company_id 
                    join recruitment_admin RA on RA.partner_id=B.id
                    where lower(A.login)=lower(%s) and H.name='Recruitment' and E.name='Admin'
                """
        cursor.execute(sql_admin, [user_name])
        data = cursor.fetchone()
        if data:
            vals = {
                'user_id': data[0],
                'user_name': data[1],
                'role': 'Superuser',
                'role_id': data[3],
                'phone': data[4],
                'email': data[5],
                'login': data[6],
                'company_id': data[7],
                'company_name': data[8],
                'admin_profile_id': data[9],
                'terms_conditions_status': data[10] if data[10] is not None else 'pending',
                'sub_role': data[2],
            }
            return vals

        sql_employer = """
            select A.id as user_id,B.name as user_name,E.name as role,
                E.id as role_id,B.phone,B.email,
                A.login as login_user_id,G.id as company_id,
                G.name as company_name,RM.id as manager_profile_id,
                A.terms_conditions_status
            from res_users A
            left join res_partner B on A.partner_id=B.id
            left join res_groups_users_rel D on A.id=D.uid
            left join res_groups E on E.id=D.gid
            JOIN ir_module_category H ON H.id = E.category_id 
            left join res_company G on G.id=A.company_id 
            left join recruitment_manager RM on RM.partner_id=B.id
            where lower(A.login)=lower(%s) and H.name='Recruitment' and E.name='Manager'
        """
        cursor.execute(sql_employer, [user_name])
        data = cursor.fetchone()
        if data:
            vals = {
                'user_id': data[0],
                'user_name': data[1],
                'role': data[2],
                'role_id': data[3],
                'phone': data[4],
                'email': data[5],
                'login': data[6],
                'company_id': data[7],
                'company_name': data[8],
                'manager_profile_id': data[9],
                'terms_conditions_status': data[10] if data[10] is not None else 'pending',
            }
            return vals

        sql_franchisee = """
            select A.id as user_id,B.name as user_name,E.name as role,
                E.id as role_id,B.phone,B.email,
                A.login as login_user_id,G.id as company_id,
                G.name as company_name,fr.id as franchisee_profile_id,
                PC.id as parliamentary_constituency_id,
                PC.parliamentary_constituency_name
               
            from res_users A
            left join res_partner B on A.partner_id=B.id
            left join res_groups_users_rel D on A.id=D.uid
            left join res_groups E on E.id=D.gid
            JOIN ir_module_category H ON H.id = E.category_id 
            left join res_company G on G.id=A.company_id 
            left join hrms_franchisee fr on fr.partner_id=B.id
            left join hrms_parliamentary_constituency PC on PC.id=fr.parliamentary_constituency_id
            where lower(A.login)=lower(%s) and H.name='Recruitment' and E.name='Franchisee'
        """
        cursor.execute(sql_franchisee, [user_name])
        data = cursor.fetchone()
        if data:
            # Fetch Assembly Constituencies
            sql_assembly = """
                SELECT C.id, C.constituency_name
                FROM hrms_constituency_hrms_franchisee_rel REL
                JOIN hrms_constituency C ON C.id = REL.hrms_constituency_id
                WHERE REL.hrms_franchisee_id = %s
            """
            cursor.execute(sql_assembly, [data[9]])
            assembly_rows = cursor.fetchall()

            # Fetch Areas
            sql_areas = """
                SELECT AR.id, AR.area, AR.constituency_id
                FROM hrms_area_hrms_franchisee_rel REL
                JOIN hrms_area AR ON AR.id = REL.hrms_area_id
                WHERE REL.hrms_franchisee_id = %s
            """
            cursor.execute(sql_areas, [data[9]])
            area_rows = cursor.fetchall()

            # Nest areas inside their assembly constituency
            assembly_constituencies = []
            for assembly in assembly_rows:
                assembly_areas = [
                    {'id': ar[0], 'area': ar[1]}
                    for ar in area_rows if ar[2] == assembly[0]
                ]
                assembly_constituencies.append({
                    'id': assembly[0],
                    'name': assembly[1],
                    'areas': assembly_areas,
                })

            vals = {
                'user_id': data[0],
                'user_name': data[1],
                'role': data[2],
                'role_id': data[3],
                'phone': data[4],
                'email': data[5],
                'login': data[6],
                'company_id': data[7],
                'company_name': data[8],
                'franchisee_profile_id': data[9],
                'parliamentary_constituency': {
                    'id': data[10],
                    'name': data[11],
                    'assembly_constituencies': assembly_constituencies,
                },
            }
            return vals
        sql_job_seeker = """
            select A.id as user_id,B.name as user_name,'Job Seeker' as role,
                E.id as role_id,B.phone,B.email,
                A.login as login_user_id,G.id as company_id,
                G.name as company_name,A.partner_id,HA.id AS applicant_id
            from res_users A
            left join res_partner B on A.partner_id=B.id
            left join res_groups_users_rel D on A.id=D.uid
            left join res_groups E on E.id=D.gid
            LEFT JOIN ir_module_category H ON H.id = E.category_id 
            left join res_company G on G.id=A.company_id 
            LEFT JOIN hr_applicant HA ON HA.partner_id = B.id
            where lower(A.login)=lower(%s) 
            and B.is_job_seeker=True
            and E.name='Job Seeker'
            LIMIT 1
        """
        cursor.execute(sql_job_seeker, [user_name])
        data = cursor.fetchone()
        if data:
            vals = {
                'user_id': data[0],
                'user_name': data[1],
                'role': data[2],
                'role_id': data[3],
                'phone': data[4],
                'email': data[5],
                'login': data[6],
                'company_id': data[7],
                'company_name': data[8],
                'partner_id': data[9],
                'applicant_id': data[10] 
            }
            return vals
    except Exception as e:
        # log exception server-side (print for dev)
        print("user_details error:", e)
        return False
    finally:
        cursor.close()


@api_view(['POST'])
def api_login_check(request):
    try:
        check_jwt_token_table_exist()
    except Exception as e:
        print("check_jwt_table error:", e)

    data = request.data
    user_name = data.get('user_name')
    password = data.get('password')

    if not user_name or not password:
        return JsonResponse({"status": "failure", "message": "user_name and password are required"},status=400)

    # fetch stored crypted password
    sql_password = "select password_crypt, password from res_users where lower(login) = lower(%s)"
    cursor = connection.cursor()
    cursor.execute(sql_password, [user_name])
    user_password_record = cursor.fetchone()
    cursor.close()

    if not user_password_record:
        return JsonResponse(
            {"status": "failure", "message": "user id and/or password are incorrect."},
            status=401
        )

    password_crypt, plain_password = user_password_record

    # Check password
    is_valid = False
    if password_crypt:
        # Hashed password (normal users)
        is_valid = validate_password(password, password_crypt)
    elif plain_password:
        # Plain text password (manual admin)
        is_valid = password == plain_password

    if not is_valid:
        return JsonResponse({"status": "failure", "message": "user password is invalid"}, status=401)

    # generate JWT token (SimpleJWT RefreshToken used in original)
    token = None
    try:
        if RefreshToken is None:
            # Simple fallback: use a pseudo token string (not secure). Install simplejwt if you need real JWTs.
            token = "token_not_generated_simplejwt_missing"
        else:
            refresh = RefreshToken()
            refresh['username'] = user_name
            refresh.access_token.payload['username'] = user_name
            token = str(refresh)
    except Exception as e:
        print("token generation error:", e)
        token = "token_generation_failed"

    # get user details using the two-role queries
    details = user_details(user_name)
    if not details:
        return JsonResponse({"status": "success", "message":"User does not exist!"})#status=200)

    # store token in jwt_token_user_list
    try:
        current_datetime_utc = dt.datetime.now(pytz.utc)
        local_timezone = pytz.timezone('Asia/Kolkata')
        current_datetime_local = current_datetime_utc.astimezone(local_timezone)
        date_str = current_datetime_local.strftime("%Y-%m-%d %H:%M:%S")

        with connection.cursor() as cursor:
            check_user_query = "SELECT user_id FROM jwt_token_user_list WHERE user_id = %s"
            cursor.execute(check_user_query, [details['user_id']])
            user_row = cursor.fetchone()
            if user_row:
                update_sql = "UPDATE jwt_token_user_list SET jwt_token = %s, create_datetime = %s WHERE user_id = %s"
                cursor.execute(update_sql, [token, date_str, details['user_id']])
            else:
                insert_sql = """INSERT INTO public.jwt_token_user_list
                    (jwt_token, user_id, user_name, role_id, role_name, create_datetime)
                    VALUES (%s, %s, %s, %s, %s, %s)"""
                cursor.execute(insert_sql, [token, details['user_id'], details['user_name'],
                                            details.get('role_id'), details.get('role'), date_str])
    except Exception as e:
        print("jwt token store error:", e)

    return JsonResponse({'status': 'success', 'authentication_token': token, 'user': details})


@api_view(['GET'])
def refresh_login_session(request):
    user_name = request.GET.get('user_name','')
    user_id = request.GET.get('user_id','')
    if user_id:
        with connection.cursor() as cursor:
            cursor.execute('''select login from res_users where id=%s''', [user_id])
            res = cursor.fetchone()
            if not res:
                return JsonResponse({'status': 'error', 'message': 'user does not exist!'})
            user_name = res[0]
    details = user_details(user_name)
    if not details:
        return JsonResponse({'status': 'error', 'message': 'user does not exist!'})
    return JsonResponse({'status': 'success', 'user': details})


@api_view(['POST'])
def createSiteLocationByEmployer(request):
    user_id = request.data.get('user_id')
    location = request.data.get('location')

    if not user_id or not location:
        return JsonResponse({"status": "failure", "message": "user_id and location are required"}, status=400)

    with connection.cursor() as cursor:
        cursor.execute('''insert into project_site_location(user_id,location) values(%s,%s)''', [user_id,location])
        return JsonResponse({'status': 'success', 'message': 'Location Created!'})

@api_view(['GET'])
def getSiteLocationByEmployer(request):
    user_id = request.GET.get('user_id')

    if not user_id:
        return JsonResponse({"status": "failure", "message": "user_id are required"}, status=400)

    with connection.cursor() as cursor:
        cursor.execute('''select id,location from project_site_location where user_id=%s''', [user_id])
        columns = [column[0] for column in cursor.description]
        mycheck = [dict(zip(columns, row)) for row in cursor.fetchall()]
        return JsonResponse(mycheck, safe=False)


@api_view(['GET'])
def getAllSiteLocation(request):
    with connection.cursor() as cursor:
        cursor.execute('''select id,location from project_site_location''')
        columns = [column[0] for column in cursor.description]
        mycheck = [dict(zip(columns, row)) for row in cursor.fetchall()]
        return JsonResponse(mycheck, safe=False)

# -------------------------------------------------------------

def getApplicantList(request):
    job_id = request.GET.get('job_id','')
    job_name = request.GET.get('job_name','')
    qualification = request.GET.get('qualification','')
    location = request.GET.get('location','')
    city = request.GET.get('city','')
    area = request.GET.get('area','')
    user_id = request.GET.get('user_id','')
    applicant_id = request.GET.get('applicant_id','')
    start_applicant_id = request.GET.get('start_applicant_id', '')
    company_id = request.GET.get('company_id','')
    role_id = request.GET.get('role_id','')  
    database_role = request.GET.get('database_role','')  
    skill = request.GET.get('skill','')
    experience = request.GET.get("experience", None)
    applicant_name = request.GET.get('applicant_name', '')
    gender = request.GET.get('gender', '')
    phone = request.GET.get('phone', '')
    # Add this line alongside job_id, skill, etc.
    keywords = request.GET.get('keywords', '')  # comma-separated
    dob_range = request.GET.get('dobRange', '')
    constituency_id = request.GET.get('constituency_id', '')
    job_post_id = request.GET.get('job_post_id', '')

    from_date, to_date = '', ''

    if dob_range:
        if dob_range.strip().lower().startswith('after'):
            # Handles "After 2010"
            year = ''.join(filter(str.isdigit, dob_range))
            from_date = f"{year}-01-01"
            to_date = ''
        elif ' - ' in dob_range:
            # Handles "1980 - 1989 (80s)", "1990 - 1999 (90s)", etc.
            parts = dob_range.split(' - ')
            from_date = parts[0].strip()          # "1980"
            to_date = parts[1].split('(')[0].strip()  # strips "(80s)" → "1989"

    job_criteria = {}
    if job_post_id:
        with connection.cursor() as jcursor:
            jcursor.execute("""
                SELECT
                    hj.work_location,
                    hj.qualification,
                    hj.gender,
                    hj.salary,
                    hj.experience_required
                FROM hr_job hj
                WHERE hj.id = %s
                LIMIT 1
            """, [job_post_id])
            jrow = jcursor.fetchone()
            if jrow:
                job_criteria = {
                    'work_location':       jrow[0] or '',
                    'qualification':       jrow[1] or '',
                    'gender':              jrow[2] or '',
                    'salary':              str(jrow[3]) if jrow[3] else '',
                    'experience_required': jrow[4] or '',
                }


    with connection.cursor() as cursor:
        query = """
            SELECT
                ia.id as attachment_id,
                ia.name as attachment_name,
                ia.mimetype,
                ha.name as applicant_name,
                ha.email_from,
                ha.partner_phone,
                ha.partner_mobile,
                ha.date_of_birth,
                ha.qualification,
                ha.location,
                ha.id as applicant_id,
                ha.experience,
                ha.preferred_job_location,
                ha.key_skills,
                ha.salary_expected,
                ha.salary_expected_extra,ha.available_to_join_weeks,
                ha.applicant_image,
                ha.age,
                ha.current_company,
                ha.current_designation,
                ha.current_monthly_gross_salary,
                ha.relevant_experience,ha.gender
            FROM hr_applicant ha
            LEFT JOIN ir_attachment ia ON ia.res_id = ha.id AND ia.res_model = 'hr.applicant' AND ia.name ILIKE %s
            LEFT JOIN hrms_area harea
                ON LOWER(TRIM(split_part(ha.location, ',', 1))) = LOWER(TRIM(harea.city))
                AND LOWER(REPLACE(TRIM(split_part(ha.location, ',', 2)), ' ', ''))
                    = LOWER(REPLACE(harea.area, ' ', ''))
        """
        params = ['%masked%']
        conditions = []

        if job_id:
            conditions.append("ha.job_id = %s")
            params.append(job_id)
        if location:
            # conditions.append("ha.location ILIKE %s")
            # params.append(f"%{location}%")
            location_list = [l.strip() for l in location.split("|")]
            location_conditions = " OR ".join(["ha.location ILIKE %s"] * len(location_list))
            print(location_conditions)
            conditions.append(f"({location_conditions})")
            params.extend([f"%{l}%" for l in location_list])
        if city:
            conditions.append("ha.location ILIKE %s")
            params.append(f"%{city}%")
        if area:
            conditions.append("ha.location ILIKE %s")
            params.append(f"%{area}%")
        if qualification:
            qual_list = [q.strip() for q in qualification.split(",") if q.strip()]
            if qual_list:
                qual_conditions = " OR ".join(["ha.qualification ILIKE %s"] * len(qual_list))
                conditions.append(f"({qual_conditions})")
                params.extend([f"%{q}%" for q in qual_list])
        if applicant_id:
            id_list = [int(x) for x in applicant_id.split(',') if x]
            conditions.append("ha.id = ANY(%s)")
            params.append(id_list)
        if database_role:
            conditions.append("ha.role ILIKE %s")
            params.append(f"%{database_role}%")

        if start_applicant_id:
            # Get the bm_code of the given applicant, then fetch all applicants
            # whose id >= that applicant's id (i.e., created from that point onward)
            conditions.append("""
                ha.id >= (
                    SELECT id FROM hr_applicant WHERE bm_code = %s LIMIT 1
                )
            """)
            params.append(start_applicant_id)
        if experience:
            conditions.append("ha.experience ILIKE %s")
            params.append(f"%{experience}%")
        if applicant_name:
            names = [n.strip() for n in applicant_name.split(",") if n.strip()]
            sub_conditions = []
            for name in names:
                # match against both the applicant's stored name and partner_name
                sub_conditions.append("(ha.name ILIKE %s OR ha.partner_name ILIKE %s)")
                params.append(f"%{name}%")
                params.append(f"%{name}%")

            conditions.append("(" + " OR ".join(sub_conditions) + ")")
        if gender:
            conditions.append("ha.gender = %s")
            params.append(gender)
        if phone:
            conditions.append("""
                (
                    ha.partner_phone ILIKE %s
                    OR ha.partner_mobile ILIKE %s
                )
            """)
            params.append(f"%{phone}%")
            params.append(f"%{phone}%")
        if skill:
            skill_list = skill.split(",")
            conditions.append(f"""ha.key_skills ILIKE ANY(%s)""")
            params.append([f"%{s.strip()}%" for s in skill_list])
        if constituency_id:
            conditions.append("harea.constituency_id = %s")
            params.append(constituency_id)

        if from_date and len(from_date) == 4:
            from_date = f"{from_date}-01-01"
        if to_date and len(to_date) == 4:
            to_date = f"{to_date}-12-31"

        if from_date and to_date:
            conditions.append("ha.date_of_birth BETWEEN %s AND %s")
            params.append(from_date)
            params.append(to_date)
        elif from_date:
            conditions.append("ha.date_of_birth >= %s")
            params.append(from_date)
        elif to_date:
            conditions.append("ha.date_of_birth <= %s")
            params.append(to_date)

        conditions.append("ha.active = true")
        conditions.append("(ha.email_from is not null or ha.partner_phone is not null or ha.partner_mobile is not null)")

        if conditions:
            query += " WHERE " + " AND ".join(conditions)
        query+=" order by ha.id DESC"
        cursor.execute(query, params)
        rows = cursor.fetchall()

        return rows, job_criteria



#=========================================================================================#
#=======================ACCURACY MATCH FUNCTION FOR GET ALL RESUMES=======================#
#=========================================================================================#
def calculate_accuracy_matching(resume_record, job_criteria):
    """
    Compare resume fields against job criteria and return a match percentage (0–100).
    Each criterion is worth an equal share. Partial text matches are counted.
    """
    if not job_criteria:
        return None

    total_criteria = 0
    matched_score = 0.0

    def tokenize(text):
        """Split text into lowercase words, stripping punctuation."""
        import re
        if not text:
            return []
        return re.findall(r'[a-zA-Z0-9]+', str(text).lower())

    def partial_match_score(source_tokens, target_text):
        """
        Returns fraction of source_tokens found in target_text tokens.
        e.g. source = ['3', 'years'], target has '3' and 'years' → 1.0
        """
        if not source_tokens:
            return 0.0
        target_tokens = set(tokenize(target_text))
        if not target_tokens:
            return 0.0
        hits = sum(1 for t in source_tokens if t in target_tokens)
        return hits / len(source_tokens)

    # --- 1. work_location vs resume location + preferred_job_location ---
    if job_criteria.get('work_location'):
        total_criteria += 1
        job_loc_tokens = tokenize(job_criteria['work_location'])
        combined_location = f"{resume_record.get('location', '')} {resume_record.get('preferred_job_location', '')}"
        score = partial_match_score(job_loc_tokens, combined_location)
        matched_score += score

    # --- 2. qualification vs resume qualification ---
    if job_criteria.get('qualification'):
        total_criteria += 1
        job_qual_tokens = tokenize(job_criteria['qualification'])
        score = partial_match_score(job_qual_tokens, resume_record.get('qualification', ''))
        matched_score += score

    # --- 3. gender vs resume (gender not directly in resume; skip if absent) ---
    # gender is stored at the DB level; if it reached the response it would be here.
    # We do a simple exact match (case-insensitive).
    if job_criteria.get('gender'):
        total_criteria += 1
        job_gender = job_criteria['gender'].strip().lower()
        resume_gender = str(resume_record.get('gender', '')).strip().lower()
        if job_gender and resume_gender and job_gender == resume_gender:
            matched_score += 1.0
        # if resume_gender is empty we give 0 for this criterion

    # --- 4. salary vs resume salary_expected ---
    if job_criteria.get('salary'):
        total_criteria += 1
        try:
            job_sal = float(''.join(filter(lambda c: c.isdigit() or c == '.', job_criteria['salary'])) or 0)
            resume_sal_raw = resume_record.get('salary_expected', '') or ''
            resume_sal = float(''.join(filter(lambda c: c.isdigit() or c == '.', resume_sal_raw)) or 0)
            if job_sal > 0 and resume_sal > 0:
                # Score based on how close resume salary expectation is to job salary.
                # Full score if resume_sal <= job_sal; tapers off above it.
                ratio = resume_sal / job_sal
                if ratio <= 1.0:
                    matched_score += 1.0          # candidate expects <= offered → perfect
                elif ratio <= 1.2:
                    matched_score += 0.5          # within 20% above → partial
                else:
                    matched_score += 0.0          # expects much more → no match
        except (ValueError, TypeError):
            pass  # unparseable salary → skip

    # --- 5. experience_required vs resume experience ---
    if job_criteria.get('experience_required'):
        total_criteria += 1
        job_exp_tokens = tokenize(job_criteria['experience_required'])
        combined_exp = f"{resume_record.get('experience', '')} {resume_record.get('relevant_experience', '')}"
        score = partial_match_score(job_exp_tokens, combined_exp)
        matched_score += score

    if total_criteria == 0:
        return None

    percentage = round((matched_score / total_criteria) * 100, 2)
    return percentage
    
# -------------------------GET RESUME--------------------------
@api_view(['GET'])
def getAllResumes(request):
    rows, job_criteria = getApplicantList(request)
    user_id = request.GET.get('user_id','')
    job_name = request.GET.get('job_name','')
    job_id = request.GET.get('job_id','')
    company_id = request.GET.get('company_id','')
    role_id = request.GET.get('role_id','') 
    keywords = request.GET.get('keywords','')
    is_live = request.GET.get('is_live',False)
    print('is_live', is_live)
    start_applicant_id = request.GET.get('start_applicant_id', '')
    applicant_id = request.GET.get('applicant_id','')
    collar_type = request.GET.get('collar_type', '').strip()
    salary_type = request.GET.get('salary_type', '').strip()

    with connection.cursor() as cursor:
        resumes = []
        for r in rows:
            shortlisted_data = []
            is_shortlisted = False
            if user_id:
                query2 = """
                    SELECT A.id as shortlisted_id, A.shortlisted_datetime, C.name as shortlisted_by
                    FROM shortlisted_details A
                    LEFT JOIN res_users B ON B.id = A.shortlisted_by
                    LEFT JOIN res_partner C ON C.id = B.partner_id
                    WHERE A.applicant_id = %s AND B.id = %s
                """
                cursor.execute(query2, [r[10], user_id])
                columns = [col[0] for col in cursor.description]
                rows2 = cursor.fetchall()
                shortlisted_data = [dict(zip(columns, row)) for row in rows2]
                if shortlisted_data:
                    is_shortlisted = True

            skills_data = []
            if user_id:
                query2 = """
                    SELECT A.id as skill_id, A.name as skill_name
                    FROM job_seeker_skill_master A
                    LEFT JOIN hr_applicant_skill_rel B ON B.skill_id = A.id
                    LEFT JOIN hr_applicant C ON C.id = B.applicant_id
                    WHERE C.id = %s
                """
                cursor.execute(query2, [r[10]])
                columns = [col[0] for col in cursor.description]
                rows2 = cursor.fetchall()
                skills_data = [dict(zip(columns, row)) for row in rows2]

            original_attachment_id=''
            original_file_name=''
            original_file_mimetype=''
            video_attachment_id=''
            video_file_name=''
            video_file_mimetype=''
            extracted_resume_attachment_id=''
            extracted_resume_file_name=''
            extracted_resume_file_mimetype=''
            if not company_id:
                query3 = """SELECT ia.id as attachment_id,ia.name as attachment_name,ia.mimetype
                            FROM hr_applicant ha LEFT JOIN ir_attachment ia ON ia.res_id = ha.id 
                            AND ia.res_model = 'hr.applicant'  where ha.id=%s AND ia.name ILIKE %s"""
                params=[r[10],'%original%']
                cursor.execute(query3,params)
                rec3 = cursor.fetchone()
                if rec3:
                    original_attachment_id = rec3[0]
                    original_file_name = rec3[1]
                    original_file_mimetype = rec3[2]
                query3 = """SELECT ia.id as attachment_id,ia.name as attachment_name,ia.mimetype
                            FROM hr_applicant ha LEFT JOIN ir_attachment ia ON ia.res_id = ha.id 
                            AND ia.res_model = 'hr.applicant'  where ha.id=%s AND ia.name ILIKE %s"""
                params=[r[10],'%Resume_video_%']
                cursor.execute(query3,params)
                rec3 = cursor.fetchone()
                if rec3:
                    video_attachment_id = rec3[0]
                    video_file_name = rec3[1]
                    video_file_mimetype = rec3[2]
                query3 = """SELECT ia.id as attachment_id,ia.name as attachment_name,ia.mimetype
                            FROM hr_applicant ha LEFT JOIN ir_attachment ia ON ia.res_id = ha.id 
                            AND ia.res_model = 'hr.applicant'  where ha.id=%s AND ia.name ILIKE %s"""
                params=[r[10],'%Extracted_job_description_to_professional_Resume%']
                cursor.execute(query3,params)
                rec3 = cursor.fetchone()
                if rec3:
                    extracted_resume_attachment_id = rec3[0]
                    extracted_resume_file_name = rec3[1]
                    extracted_resume_file_mimetype = rec3[2]
            applied_job_details = []
            query = """select hj.id,s.id as stage_id,s.name as stage_name,hj.id as job_post_id,hj.name as applied_job_name,
                        hr.id AS role_id,hr.name AS role_name,aj.id as rec_id,history.reason,aj.match_score,aj.match_resp,
                        hr.collar_type, aj.salary_type, aj.expected_salary
                        from applied_jobs aj 
                        LEFT JOIN hr_recruitment_stage s ON s.id = aj.stage_id 
                        LEFT JOIN hr_job hj ON hj.id = aj.job_id 
                        LEFT JOIN hr_role hr ON hr.id = aj.job_role_id 
                        left join hr_applicant_status_history history on history.applied_job_id = aj.id and history.stage_id=aj.stage_id"""
            params2 = [r[10]]
            conditions2 = ["aj.applicant_id = %s"]
            if job_name:
                conditions2.append("hj.name = %s")
                params2.append(job_name)
            if job_id:
                conditions2.append("hj.id = %s")
                params2.append(job_id)
            if company_id:
                conditions2.append("hj.company_id = %s")
                params2.append(company_id)
            if role_id:
                conditions2.append("hr.id = %s")
                params2.append(role_id)
            if collar_type:
                conditions2.append("LOWER(hr.collar_type) = LOWER(%s)")   # TODO: confirm column name
                params2.append(collar_type)
            if salary_type:
                conditions2.append("LOWER(aj.salary_type) = LOWER(%s)")   # TODO: confirm column name
                params2.append(salary_type)
            if user_id:
                conditions2.append("(hj.create_uid = %s OR hj.hr_responsible_id = %s)")
                params2.extend([user_id, user_id])
            if conditions2:
                query += " WHERE " + " AND ".join(conditions2)
            cursor.execute(query,params2)
            rec = cursor.fetchall()

            cursor.execute("""select A.id from register_LiveSession A where A.applicant_id =%s and A.status='live'""",[r[10]])
            live_data = cursor.fetchone()
            for raj in rec:
                meet_data=''
                if live_data:
                    cursor.execute("""select B.room_name,B.scheduled_at,B.interview_type from register_LiveSessionJobs B 
                            where B.livesession_id=%s and job_id=%s""", [live_data[0],raj[0]])
                    meet_data = cursor.fetchone()
                cursor.execute("""select B.scheduled_at from register_LiveSessionJobs B left join register_LiveSession A on A.id=B.livesession_id
                            where A.applicant_id=%s and job_id=%s""", [r[10],raj[0]])
                schedule_data = cursor.fetchone()
                scheduled_at = timezone.localtime(schedule_data[0]) if schedule_data and schedule_data[0] else None
                cursor.execute("""select ce.id as event_id,ce.start,ce.stop,ce.name AS interview_title,
                        ce.preferred_datetime_status,ce.write_uid 
                        from calendar_event ce 
                        left JOIN calendar_event_res_partner_rel cp_rel ON cp_rel.calendar_event_id = ce.id
                        left JOIN res_partner rp ON cp_rel.res_partner_id = rp.id
                        left JOIN hr_applicant ha ON ha.partner_id = rp.id
                        left JOIN hr_job hj ON hj.id = ce.job_post_id
                        where ha.id=%s and hj.id=%s
                """,[r[10],raj[0]])
                event = cursor.fetchone()
                applied_job_details.append({'rec_id':raj[7],'applied_job_id':raj[0],'stage_id':raj[1],'stage_name':raj[2],'job_post_id':raj[3],
                                            'job_post_name':raj[4],'role_id':raj[5],'role_name':raj[6],
                                            'live': True if live_data and live_data != None else False,
                                            'room_name': meet_data[0] if meet_data and meet_data != None else False,
                                            'interview_type': meet_data[2] if meet_data and meet_data != None else False,
                                            'scheduled_at': scheduled_at.strftime("%Y-%m-%d %H:%M:%S") if scheduled_at else None,
                                            "event_id":event[0] if event else '',
                                            "event_start":event[1]+ timedelta(hours=5, minutes=30) if event else '',
                                            "event_stop":event[2]+ timedelta(hours=5, minutes=30) if event else '',
                                            "event_title":event[3] if event else '',
                                            "preferred_datetime_status":event[4] if event else '','reason':raj[8],
                                            "match_score":raj[9],
                                            "collar_type": raj[11],
                                            "salary_type": raj[12],
                                            "expected_salary": raj[13],})
            user_name = ''

            user_id_from_partner = ''
            if r[10] or applicant_id:

                cursor.execute("""
                    SELECT ru.id AS user_id,
                        ru.login AS user_name
                    FROM hr_applicant ha
                    LEFT JOIN res_partner rp ON rp.id = ha.partner_id
                    LEFT JOIN res_users ru ON ru.partner_id = rp.id
                    WHERE ha.id = %s
                """, [r[10]])

                user_rec = cursor.fetchone()

                if user_rec:
                    user_id_from_partner = user_rec[0]
                    user_name = user_rec[1]
            final = {
                "attachment_id": r[0],
                "file_name": r[1],
                "mimetype": r[2],
                "applicant_name": r[3],
                "email": r[4],
                "phone": r[5],
                "mobile": r[6],
                "date_of_birth": str(r[7]) if r[7] else None,
                "qualification": r[8],
                "location": r[9],
                "url": f'{django_url}/view/resume?attachment_id={r[0]}' if r[0] else '',   # ← was already there
                "original_attachment_id": original_attachment_id,                           # ← was already there
                "original_file_name": original_file_name,                                   # ← was already there
                "original_file_mimetype": original_file_mimetype, 
                "original_url": f'{django_url}/view/resume?attachment_id={original_attachment_id}' if original_attachment_id else '',                          # ← was already there
                "video_attachment_id": video_attachment_id,                           # ← was already there
                "video_file_name": video_file_name,                                   # ← was already there
                "video_file_mimetype": video_file_mimetype,# ← was already there]
                "video_url": f'{django_url}/view/resume?attachment_id={video_attachment_id}' if video_attachment_id else '',
                "extracted_resume_attachment_id": extracted_resume_attachment_id,
                "extracted_resume_file_name": extracted_resume_file_name,
                "extracted_resume_file_mimetype": extracted_resume_file_mimetype,
                "extracted_resume_url": f'{django_url}/view/resume?attachment_id={extracted_resume_attachment_id}' if extracted_resume_attachment_id else '',
                "applied_job_details": applied_job_details,                                 # ← was already there
                "applicant_id": r[10],
                "skills_data": skills_data,                                                 # ← was already there
                "experience": r[11],
                "preferred_job_location": r[12],
                "key_skills": r[13],
                "salary_expected": "".join(str(v) for v in [r[14], r[15]] if v),
                "available_to_join_weeks": r[16],
                "applicant_image_view_link": f'{django_url}/api/applicant-image/{r[10]}/' if r[17] else None,
                "age": r[18],
                "current_company": r[19],
                "current_designation": r[20],
                "current_monthly_gross_salary": r[21],
                "relevant_experience": r[22],'live': True if live_data and live_data != None else False,
                "gender": r[23],
                "accuracy_matching": None,
                "user_id": user_id_from_partner,
                "user_name": user_name,
            }
            # --- Accuracy matching against job criteria ---
            if job_criteria:
                final["accuracy_matching"] = calculate_accuracy_matching(final, job_criteria)
            
            if (role_id or collar_type or salary_type) and applied_job_details == []:
                pass
            elif is_live and is_live == 'true':
                if live_data and live_data != None:
                    resumes.append(final)
            else:
                resumes.append(final)
        return JsonResponse(resumes, safe=False)

#-----------------PROGRESS BAR IN RESUME--------------
import json
from django.http import StreamingHttpResponse

def keyword_search_progress(request):
    """
    SSE endpoint: streams keyword search progress to the frontend.
    Query params: same as getAllResumes (applicant_ids passed from frontend)
    """
    import base64, tempfile, os

    applicants, _ = getApplicantList(request)
    applicant_id_list = [row[10] for row in applicants if len(row) > 10]
    role_id = request.GET.get('role_id','')
    job_name = request.GET.get('job_name','')
    company_id = request.GET.get('company_id', '')
    if role_id:
        with connection.cursor() as cursor:
            query = """select Distinct aj.applicant_id from applied_jobs aj 
                        LEFT JOIN hr_recruitment_stage s ON s.id = aj.stage_id 
                        LEFT JOIN hr_job hj ON hj.id = aj.job_id 
                        LEFT JOIN hr_role hr ON hr.id = aj.job_role_id"""
            params2 = [applicant_id_list]
            conditions2 = ["aj.applicant_id = ANY(%s)"]
            if job_name:
                conditions2.append("hj.name = %s")
                params2.append(job_name)
            if company_id:
                conditions2.append("hj.company_id = %s")
                params2.append(company_id)
            if role_id:
                conditions2.append("hr.id = %s")
                params2.append(role_id)
            if conditions2:
                query += " WHERE " + " AND ".join(conditions2)
            cursor.execute(query, params2)
            rec = cursor.fetchall()
            filtered_ids = [row[0] for row in rec]

            # ✅ Filter applicants
            if filtered_ids:
                applicant_id_list = [row for row in applicant_id_list if row in filtered_ids]
            else:
                applicant_id_list = []

    keywords = request.GET.get('keywords', '') 
    keyword_list = [k.strip().lower() for k in keywords.split(',') if k.strip()]

    if not applicant_id_list:
        with connection.cursor() as cursor:
            cursor.execute("""
                SELECT ha.id FROM hr_applicant ha
                WHERE (ha.email_from IS NOT NULL OR ha.partner_phone IS NOT NULL OR ha.partner_mobile IS NOT NULL)
            """)
            # applicant_id_list = [row[0] for row in cursor.fetchall()]

    

    def event_stream():
        print("Event Function is called.")
        if not keyword_list or not applicant_id_list:
            yield f"data: {json.dumps({'status': 'done', 'matched': 0, 'total': 0, 'percent': 100})}\n\n"
            return

        total = len(applicant_id_list)
        print(f"\n[Keyword Search] Processing started. Total resumes to be processed: {total}")
        

        with connection.cursor() as cursor:
            cursor.execute("""
                SELECT res_id, db_datas, mimetype FROM ir_attachment
                WHERE res_id = ANY(%s)
                AND res_model = 'hr.applicant'
                AND name ILIKE %s
            """, [applicant_id_list, '%original%'])
            attachments = {row[0]: (row[1], row[2]) for row in cursor.fetchall()}

        from resume_api.views import extract_text_from_pdf, extract_text_using_ocr, extract_text_from_docx

        matched = []
        for idx, applicant_id in enumerate(applicant_id_list, start=1):
            try:
                att = attachments.get(applicant_id)
                if att and att[0]:
                    file_bytes = base64.b64decode(att[0])
                    mimetype = att[1] or ''
                    resume_text = ''

                    if 'pdf' in mimetype:
                        tmp = tempfile.NamedTemporaryFile(delete=False, suffix='.pdf')
                        tmp.write(file_bytes)
                        tmp.close()
                        resume_text = extract_text_from_pdf(tmp.name)
                        if not resume_text:
                            resume_text = extract_text_using_ocr(tmp.name)
                        os.unlink(tmp.name)
                    elif 'word' in mimetype or 'docx' in mimetype:
                        tmp = tempfile.NamedTemporaryFile(delete=False, suffix='.docx')
                        tmp.write(file_bytes)
                        tmp.close()
                        resume_text = extract_text_from_docx(tmp.name)
                        os.unlink(tmp.name)

                    if any(kw in (resume_text or '').lower() for kw in keyword_list):
                        matched.append(applicant_id)

            except Exception as e:
                print(f"[Keyword Search] Error for applicant {applicant_id}: {e}")

            percent = round((idx / total) * 100)
            print(f"[Keyword Search] {idx}/{total} resumes processed ({percent}% complete)")

            yield f"data: {json.dumps({'status': 'progress', 'processed': idx, 'total': total, 'percent': percent, 'matched': len(matched)})}\n\n"

        print(f"[Keyword Search] Processing complete. Total resumes identified using keyword: {len(matched)}")
        yield f"data: {json.dumps({'status': 'done', 'processed': total, 'total': total, 'percent': 100, 'matched': len(matched), 'matched_ids': matched})}\n\n"

    response = StreamingHttpResponse(event_stream(), content_type='text/event-stream')
    response['Cache-Control'] = 'no-cache'
    response['X-Accel-Buffering'] = 'no'
    return response
    

@api_view(['GET'])
def getApplicantImage(request, applicant_id):
    """
    Serve the applicant's extracted photo from hr_applicant.applicant_image.
    The image is stored as a base64 PNG string.
    Visiting the URL renders the image directly in the browser / allows save.
    """
    import base64
    from django.http import HttpResponse

    with connection.cursor() as cursor:
        cursor.execute(
            "SELECT applicant_image FROM hr_applicant WHERE id = %s LIMIT 1;",
            [applicant_id]
        )
        row = cursor.fetchone()

    if not row or not row[0]:
        return HttpResponse(status=404)

    try:
        image_bytes = base64.b64decode(row[0])
    except Exception:
        return HttpResponse(status=500)

    return HttpResponse(image_bytes, content_type="image/png")


@api_view(['POST'])
def create_shortlisted(request):
    applicant_id = request.data.get('applicant_id')
    user_id = request.data.get('user_id')
    applied_job_id = request.data.get('applied_job_id')
    shortlisted_datetime = request.data.get('datetime')

    if not applicant_id or not user_id:
        return JsonResponse({
            "status": False,
            "message": "applicant_id and user_id are required"
        }, status=400)

    # If datetime not provided → use current time
    if not shortlisted_datetime:
        shortlisted_datetime = timezone.now()

    try:
        with connection.cursor() as cursor:

            # 1️⃣ Get or Create "Shortlisted" Stage
            stage_query = """
                SELECT id FROM hr_recruitment_stage
                WHERE LOWER(name) = LOWER(%s)
                LIMIT 1
            """
            cursor.execute(stage_query, ["Shortlisted"])
            stage = cursor.fetchone()

            if not stage:
                insert_stage_query = """
                    INSERT INTO hr_recruitment_stage (name, create_date)
                    VALUES (%s, %s)
                    RETURNING id
                """
                cursor.execute(insert_stage_query, [
                    "Shortlisted",
                    timezone.now()
                ])
                stage_id = cursor.fetchone()[0]
            else:
                stage_id = stage[0]

            # 2️⃣ Update applicant stage
            update_applicant_query = """
                UPDATE applied_jobs
                SET stage_id = %s,
                    write_date = %s
                WHERE job_id = %s and applicant_id=%s
            """
            cursor.execute(update_applicant_query, [
                stage_id,
                timezone.now(),
                applied_job_id,applicant_id
            ])

            # 3️⃣ Optional: insert into shortlisted_details (tracking table)
            check_query = """
                SELECT id FROM shortlisted_details
                WHERE applicant_id=%s AND shortlisted_by=%s
            """
            cursor.execute(check_query, [applicant_id, user_id])
            existing = cursor.fetchone()

            # if existing:
            #     return JsonResponse({
            #         "status": False,
            #         "message": "Already shortlisted"
            #     })

            insert_query = """
                INSERT INTO shortlisted_details
                (applicant_id, shortlisted_by, shortlisted_datetime)
                VALUES (%s, %s, %s)
                RETURNING id
            """

            cursor.execute(insert_query, [
                applicant_id,
                user_id,
                shortlisted_datetime
            ])

            new_id = cursor.fetchone()[0]

        return JsonResponse({
            "status": True,
            "message": "Applicant moved to Shortlisted stage",
            "shortlisted_id": new_id,'stage_name':'Shortlisted'
        })

    except Exception as e:
        return JsonResponse({
            "status": False,
            "error": str(e)
        }, status=500)


@api_view(['POST'])
def update_applied_job_status(request):
    applicant_id = request.data.get('applicant_id')
    applied_job_id = request.data.get('applied_job_id')
    stage_name = request.data.get('stage_name')
    reason = request.data.get('reason','')
    user_id = request.data.get('user_id','')

    allowed_stages = ['Applied', 'Rejected', 'Confirmed']
    if stage_name not in allowed_stages:
        return Response({"status": False, "message": "Invalid stage name"}, status=400)

    try:
        with connection.cursor() as cursor:
            stage_query = """
                SELECT id FROM hr_recruitment_stage
                WHERE LOWER(name) = LOWER(%s)
                LIMIT 1
            """
            cursor.execute(stage_query, [stage_name])
            stage = cursor.fetchone()

            if not stage:
                insert_stage_query = """
                    INSERT INTO hr_recruitment_stage (name, create_date)
                    VALUES (%s, %s)
                    RETURNING id
                """
                cursor.execute(insert_stage_query, [
                    stage_name,
                    timezone.now()
                ])
                stage_id = cursor.fetchone()[0]
            else:
                stage_id = stage[0]

            # 2️⃣ Update applicant stage
            update_applicant_query = """
                UPDATE applied_jobs
                SET stage_id = %s,
                    write_date = %s
                WHERE job_id = %s and applicant_id=%s
            """
            cursor.execute(update_applicant_query, [
                stage_id,
                timezone.now(),
                applied_job_id,applicant_id
            ])

            if reason and user_id:
                print(reason,user_id)
                cursor.execute("""Select id from applied_jobs where job_id = %s and applicant_id=%s""",[applied_job_id,applicant_id])
                applied_job_rec_id = cursor.fetchone()
                print(applied_job_rec_id)
                insert_history_query = """
                        Insert into hr_applicant_status_history(stage_id,date,user_id,applied_job_id,reason) 
                        values(%s,%s,%s,%s,%s)"""
                cursor.execute(insert_history_query, [
                    stage_id,timezone.now(),
                    user_id, applied_job_rec_id if applied_job_rec_id else None,reason
                ])

        return JsonResponse({
            "status": True,
            "message": f'Applicant moved to {stage_name} stage',
            'stage_name':stage_name,'applied_job_id':applied_job_id,'applicant_id':applicant_id,'reason':reason
        })

    except Exception as e:
        return JsonResponse({
            "status": False,
            "error": str(e)
        }, status=500)

@api_view(["GET"])
def viewResume(request):
    attach_id = request.GET.get('attachment_id')

    if not attach_id:
        return JsonResponse({'error': 'Attachment ID is required'}, status=400)

    try:
        attach_id = int(attach_id)
    except ValueError:
        return JsonResponse({'error': 'Invalid attachment ID'}, status=422)

    try:
        # Authenticate
        common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")
        uid = common.authenticate(odoo_db, odoo_username, odoo_password, {})

        if not uid:
            return JsonResponse(
                {"status": "error", "message": "Odoo Authentication Failed"},
                status=500
            )

        models = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/object")

        # ✅ READ attachment properly
        attachment = models.execute_kw(
            odoo_db,
            uid,
            odoo_password,
            'ir.attachment',
            'read',
            [[attach_id]],
            {'fields': ['name', 'datas', 'mimetype']}
        )

        if not attachment:
            return JsonResponse({'error': 'Attachment not found'}, status=404)

        attachment = attachment[0]   # read() returns list

        file_data = base64.b64decode(attachment['datas'] or b'')
        
        filename = attachment.get('name') or 'file'

        mimetype = attachment.get("mimetype")
        print(filename)
        if not mimetype and filename:
            mimetype, _ = mimetypes.guess_type(filename)
        if not mimetype:
            if file_data.startswith(b'%PDF'):
                mimetype = "application/pdf"
            elif file_data.startswith(b'\x89PNG'):
                mimetype = "image/png"
            elif file_data.startswith(b'\xff\xd8'):
                mimetype = "image/jpeg"
            elif file_data.startswith(b'PK'):
                mimetype = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            else:
                mimetype = "application/octet-stream"

        print(mimetype)

        # check if extension exists
        if not os.path.splitext(filename)[1]:
            ext = mimetypes.guess_extension(mimetype)
            print(ext)
            if ext:
                filename = f"{filename}{ext}"
        print(filename)

        response = HttpResponse(
            file_data,
            content_type=mimetype
        )

        response['Content-Disposition'] = f'inline; filename="{filename}"'
        #response["X-Frame-Options"] = "ALLOWALL"
        response["Access-Control-Allow-Origin"] = "*"
        return response

    except Exception as e:
        return JsonResponse({'error': str(e)}, status=500)


@api_view(["GET"])
def get_job_positions(request):
    company_id = request.GET.get("company_id", None)
    job_type = request.GET.get("job_type", None)
    job_name = request.GET.get("job_name", None)
    job_id = request.GET.get("job_id", None)
    phone_number = request.GET.get("phone_number", None)
    company_name = request.GET.get("company_name", None)
    qualification = request.GET.get("qualification", None)
    location = request.GET.get("location", None)
    city = request.GET.get("city", None)
    area = request.GET.get("area", None)
    role_id = request.GET.get("role_id", None)
    applicant_id = request.GET.get("applicant_id", None)
    skill = request.GET.get("skill", None)
    experience = request.GET.get("experience", None)
    constituency_id = request.GET.get("constituency_id", None)
    user_id = request.GET.get("user_id", None)
    gender = request.GET.get("gender", None)
    country_code = request.GET.get("country_code", None)
    salary_type = request.GET.get("salary_type", None)
    collar_type = request.GET.get("collar_type", None)
    languages = json.loads(request.GET.get("languages", "[]"))
    lang = ",".join(languages)

    with connection.cursor() as cursor:
        query = """
            SELECT 
                A.id as job_id,
                A.name as job_name,
                A.no_of_recruitment,
                A.description,
                C.id as department_id,
                C.name as department_name,
                B.street, B.street2, B.city,
                D.id as country_id,
                D.name as country_name,
                D.code as country_code,
                E.name as state_name,
                B.zip,
                rc.name as company_name,
                rc.email as company_email,
                rc.phone as company_phone,
                COALESCE(ajc.applicant_count, 0) AS applicant_count,
                CASE 
                    WHEN %s IS NOT NULL AND A.company_id = %s 
                    THEN TRUE
                    ELSE FALSE
                END AS is_edit,
                CASE 
                    WHEN %s IS NOT NULL AND EXISTS (
                        SELECT 1 FROM applied_jobs aj
                        WHERE aj.job_id = A.id 
                        AND aj.applicant_id = %s
                    )
                    THEN TRUE
                    ELSE FALSE
                END AS is_applied,
                A.state,
                A.job_type,
                A.salary,
                A.age_limit,
                A.experience_required,
                A.work_location,
                A.responsibilities,
                A.requirements,
                A.benefits,
                A.manpower_consultants,
                A.qualification,
                A.gender,
                A.posted_on,
                hr.id AS role_id,
                hr.name AS role_name,A.phone_number,A.working_hours,jf.name as job_fair_name,
                jf.id as job_fair_id,jf.date_start,jf.date_end,
                A.salary_type,A.collar_type,A.language
            FROM hr_job A 
            LEFT JOIN res_partner B ON A.address_id = B.id
            LEFT JOIN hr_department C ON A.department_id = C.id
            LEFT JOIN res_country D ON B.country_id = D.id
            LEFT JOIN res_country_state E ON E.id = B.state_id 
            LEFT JOIN res_company rc ON rc.id = A.company_id
            LEFT JOIN hr_role hr ON hr.id = A.job_role_id
            LEFT JOIN job_fair jf ON jf.id = A.job_fair_id and jf.mode='online' AND NOW() BETWEEN jf.date_start AND jf.date_end
            LEFT JOIN (
                    SELECT job_id, COUNT(*) AS applicant_count
                    FROM applied_jobs
                    GROUP BY job_id
                ) ajc ON ajc.job_id = A.id
            LEFT JOIN hrms_area ha ON ha.area = A.work_location  
             
        """
        params = [company_id, company_id, applicant_id, applicant_id]
        conditions = []

        if job_type:
            conditions.append("A.job_type = %s")
            params.append(job_type)
        if company_id:
            conditions.append("A.company_id = %s")
            params.append(company_id)
        if country_code:
            conditions.append("UPPER(D.code) = UPPER(%s)")
            params.append(country_code.strip())   
        if company_name:
            conditions.append("rc.name ilike %s")
            params.append(f"%{company_name}%")
        if location:
            # conditions.append("A.work_location ILIKE %s")
            # params.append(f"%{location}%")
            location_list = [l.strip() for l in location.split("|")]
            location_conditions = " OR ".join(["A.work_location ILIKE %s"] * len(location_list))
            conditions.append(f"({location_conditions})")
            params.extend([f"%{l}%" for l in location_list])
        if area:
            area_list = [a.strip() for a in area.split(",")]
            area_conditions = " OR ".join(["A.work_location ILIKE %s"] * len(area_list))
            conditions.append(f"({area_conditions})")
            params.extend([f"%{a}%" for a in area_list])

        if city and not area:  # only use city filter if area is NOT provided
            city_list = [c.strip() for c in city.split(",")]
            city_conditions = " OR ".join(["A.work_location ILIKE %s"] * len(city_list))
            conditions.append(f"({city_conditions})")
            params.extend([f"%{c}%" for c in city_list])
        if qualification:
            conditions.append("A.qualification ILIKE %s")
            params.append(f"%{qualification}%")
        if job_name:
            conditions.append("A.name ILIKE %s")
            params.append(f"%{job_name}%")
        if job_id:
            id_list = [int(x) for x in job_id.split(',') if x]
            conditions.append("A.id = ANY(%s)")
            params.append(id_list)
        if phone_number:
            conditions.append("A.phone_number ilike %s")
            params.append(f"%{phone_number}%")

        if experience:
            conditions.append("A.experience_required ILIKE %s")
            params.append(f"%{experience}%")
        if role_id:
            conditions.append("hr.id = %s")
            params.append(role_id)
        if user_id:
            conditions.append("(A.create_uid = %s OR A.hr_responsible_id = %s)")
            params.extend([user_id, user_id])
        if constituency_id:
            conditions.append("""
                EXISTS (
                    SELECT 1 FROM hrms_area ha
                    WHERE ha.constituency_id = %s
                    AND (
                        A.work_location ILIKE '%%' || ha.area || '%%'
                        OR A.work_location ILIKE '%%' || ha.city || '%%'
                    )
                )
            """)
            params.append(constituency_id)
        if skill:
            skill_list = skill.split(",")

            conditions.append(f"""
                EXISTS (
                    SELECT 1 FROM hr_job_skill_rel rel
                    JOIN job_seeker_skill_master s ON s.id = rel.skill_id
                    WHERE rel.job_id = A.id
                    AND s.name ILIKE ANY(%s)
                )
            """)

            params.append([f"%{s.strip()}%" for s in skill_list])
        if gender:
            conditions.append("A.gender = %s")
            params.append(gender)
        if salary_type:
            conditions.append("LOWER(A.salary_type) = LOWER(%s)")
            params.append(salary_type)
        if collar_type:
            conditions.append("LOWER(A.collar_type) = LOWER(%s)")
            params.append(collar_type)
        if lang:
            conditions.append("LOWER(A.language) = LOWER(%s)")
            params.append(lang)

        conditions.append('A.state = %s')
        params.append('recruit')
        conditions.append("REPLACE(REPLACE(LOWER(rc.name), '-', ''), ' ', '') NOT LIKE %s")
        params.append('%macademy%')
        conditions.append("REPLACE(REPLACE(LOWER(rc.name), '-', ''), ' ', '') NOT LIKE %s")
        params.append('%bluemazdoor%')
        if conditions:
            query += " WHERE " + " AND ".join(conditions)
        query+= " order by A.id DESC"
        cursor.execute(query, params)
        rows = cursor.fetchall()
        columns = [col[0] for col in cursor.description]

        result = []
        for r in rows:
            job = dict(zip(columns, r))
            job["thumbnail"] = f"{django_url}/get_company_logo?company_id={r[0]}"
            cursor.execute("""SELECT id as attachment_id, datas_fname as job_video_filename 
                FROM ir_attachment WHERE res_id = %s AND res_model = 'hr.job' 
                AND name = 'job_video'
                ORDER BY id DESC LIMIT 1""", [job.get('job_id')])
            attach = cursor.fetchone()
            job["job_video_url"] = None
            job["attachment_id"] = None
            job["job_video_filename"] = None
            print(f"[VIDEO DEBUG] job_id={job.get('job_id')}")
            print(f"[VIDEO DEBUG] ir_attachment result: {attach}")

            if attach and attach[0]:
                job["job_video_url"] = f"{django_url}/get_job_video?attachment_id={attach[0]}"
                job["attachment_id"] = attach[0]
                # datas_fname is None, fallback to hr_job.job_video_filename
                if attach[1]:
                    job["job_video_filename"] = attach[1]
                else:
                    cursor.execute("SELECT job_video_filename FROM hr_job WHERE id = %s", [job.get('job_id')])
                    fname_row = cursor.fetchone()
                    job["job_video_filename"] = fname_row[0] if fname_row and fname_row[0] else None
                    print(f"[VIDEO DEBUG] job_video_filename from hr_job: {job['job_video_filename']}")
            else:
                print(f"[VIDEO DEBUG] ⚠️ No video in ir_attachment, checking hr_job.job_video field...")
                
                cursor.execute("""SELECT job_video FROM hr_job WHERE id = %s""", [job.get('job_id')])
                job_video_row = cursor.fetchone()
                print(f"[VIDEO DEBUG] hr_job.job_video result: {job_video_row}")
                if job_video_row and job_video_row[0]:
                    print(f"[VIDEO DEBUG] ✅ Video found in hr_job.job_video field")
                    job["job_video_url"] = f"{django_url}/get_job_video_field?job_id={job.get('job_id')}"
                    job["attachment_id"] = None
                    job["job_video_filename"] = None
                else:
                    print(f"[VIDEO DEBUG] ❌ No video found anywhere for job_id={job.get('job_id')}")
            job.pop("job_video", None)  

            skill_details = []
            query2 = """select B.id,B.name from hr_job_skill_rel A left join job_seeker_skill_master B on A.skill_id=B.id 
                        where A.job_id=%s"""
            params= [r[0]]
            if skill:
                skill_list = skill.split(",")
                query2 += " AND B.name ILIKE ANY(%s)"
                params.append([f"%{s.strip()}%" for s in skill_list])
            cursor.execute(query2,params)
            rec = cursor.fetchall()
            for r in rec:
                skill_details.append({'skill_id':r[0],'skill_name':r[1]})
            job['skill_details'] = skill_details
            result.append(job)

        if not rows: return JsonResponse( {"status": "error", "message": "No job positions found"}, status=404 )    

        return JsonResponse(result, safe=False)


@api_view(["POST"])
def apply_job(request):
    applicant_id = request.data.get("applicant_id")
    role_id = request.data.get("role_id")
    job_id = request.data.get("job_id")
    job_fair_id = request.data.get("job_fair_id",'')
    selected_date = request.data.get("selected_date",'')
    selected_time = request.data.get("selected_time",'')

    if not applicant_id or not role_id or not job_id:
        return JsonResponse(
            {
                "status": False,
                "message": "applicant_id, role_id and job_id are required",
            },
            status=400,
        )

    try:
        # Authenticate
        common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")
        uid = common.authenticate(odoo_db, odoo_username, odoo_password, {})

        if not uid:
            return JsonResponse(
                {"status": "error", "message": "Odoo Authentication Failed"},
                status=500
            )

        models = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/object")

        with connection.cursor() as cursor:
            # Get (or create) stage 'applied'
            cursor.execute(
                """
                SELECT id
                FROM hr_recruitment_stage
                WHERE LOWER(name) = 'applied'
                LIMIT 1
                """
            )
            stage_row = cursor.fetchone()

            if not stage_row:
                now = timezone.now()
                cursor.execute(
                    """
                    INSERT INTO hr_recruitment_stage (name, create_date, write_date)
                    VALUES (%s, %s, %s)
                    RETURNING id
                    """,
                    ["Applied", now, now],
                )
                stage_id = cursor.fetchone()[0]
            else:
                stage_id = stage_row[0]

            if job_id and job_id != 'null':
                cursor.execute("""select job_role_id, job_fair_id from hr_job where id=%s""",[job_id])
                job_details = cursor.fetchone()

                if job_details:
                    result = ''
                    try:
                        result = calculate_resume_job_score(applicant_id=applicant_id,job_id=job_id)
                    except Exception as e:
                        print(e)
                    score_details = result["score_details"] if result and  result["score_details"] else None
                    match_percentage = score_details["match_percentage"] if score_details else None
                    applied_job_id = models.execute_kw(odoo_db, uid, odoo_password,
                        'applied.jobs',  # replace with actual model name
                        'create',
                        [{
                            'applicant_id': applicant_id,
                            'job_id': job_id,
                            'job_role_id': job_details[0],
                            'stage_id': stage_id,
                            'job_fair_id': job_details[1] if job_details[1] else False,
                            'match_score': match_percentage if match_percentage else False,
                            'match_resp': score_details if score_details else False,
                        }]
                    )

            if selected_date and selected_date != 'null' and selected_time and selected_time != 'null':

                start_hour, end_hour = selected_time.split("-")

                start_dt = datetime.strptime(
                    f"{selected_date} {start_hour}:00",
                    "%d-%m-%Y %H:%M"
                )

                end_dt = datetime.strptime(
                    f"{selected_date} {end_hour}:00",
                    "%d-%m-%Y %H:%M"
                )
                start_dt_utc = start_dt - timedelta(hours=5, minutes=30)
                end_dt_utc = end_dt - timedelta(hours=5, minutes=30)
                cursor.execute("""select partner_id,name from hr_applicant where id=%s""", [applicant_id])
                partner_id = cursor.fetchone()
                print(partner_id)

                if partner_id:
                    event_id = models.execute_kw(odoo_db, uid, odoo_password,
                        'calendar.event',
                        'create',
                        [{
                            'name': f'Applicant ID: {applicant_id}({partner_id[1]}),Job Post: {job_id}',
                            'preferred_datetime_status': 'Not Accepted',
                            'job_post_id': job_id,
                            'start': start_dt_utc.strftime('%Y-%m-%d %H:%M:%S'),
                            'stop': end_dt_utc.strftime('%Y-%m-%d %H:%M:%S'),
                            'partner_ids': [(6, 0, [partner_id[0]])]
                        }]
                    )

        return JsonResponse(
            {
                "status": True,
                "message": "Job have been applied successfully.",
            }
        )

    except Exception as e:
        return JsonResponse(
            {
                "status": False,
                "message": "Failed to apply job",
                "error": str(e),
            },
            status=500,
        )


@api_view(["GET"])
def get_unique_job_positions(request):
    with connection.cursor() as cursor:
        query = """
        SELECT DISTINCT ON (A.name)
            A.name as job_name,
            R.id AS role_id,
            R.name AS role_name
        FROM hr_job A
        LEFT JOIN hr_role R ON A.job_role_id = R.id
        ORDER BY A.name, A.id DESC
        """
        cursor.execute(query)
        rows = cursor.fetchall()

        columns = [col[0] for col in cursor.description]

        result = []
        for row in rows:
            job = dict(zip(columns, row))
            result.append(job)

        cursor.close()

    return JsonResponse(result, safe=False)


@api_view(["GET"])
def get_company_logo(request):
    company_id = request.GET.get('company_id')
    if not company_id:
        return HttpResponse("Company ID is required", status=400)

    try:
        client = erppeek.Client(odoo_url, odoo_db, odoo_username, odoo_password)
        company = client.model('res.company').browse(int(company_id))

        if not company.logo:
            return HttpResponse("No logo found for the company", status=404)

        logo_base64 = company.logo
        logo_data = base64.b64decode(logo_base64)

        try:
            from PIL import Image
            import io

            img = Image.open(io.BytesIO(logo_data))
            image_type = (img.format or "").lower()
        except Exception:
            image_type = "png"

        if not image_type:
            image_type = "png"

        response = HttpResponse(content_type=f'image/{image_type}')
        response.write(logo_data)
        response['Content-Disposition'] = f'inline; filename="company_logo.{image_type}"'
        return response

    except Exception as e:
        return HttpResponse(f"An error occurred: {str(e)}", status=500)


@api_view(['GET'])
def get_skills(request):
    role_id = request.GET.get('role_id', None)
    with connection.cursor() as cursor:
        query = """SELECT jsm.id as skill_id, jsm.name as skill_title, jsm.description as skill_description 
                   FROM job_seeker_skill_master jsm"""
        params = []

        if role_id:
            query += " WHERE jsm.job_role_id = %s"
            params.append(role_id)

        cursor.execute(query, params)
        mycheck = [dict(line) for line in
                   [zip([column[0] for column in cursor.description], row) for row in cursor.fetchall()]]
        cursor.close()
        return JsonResponse(mycheck, safe=False)


@api_view(['GET'])
def get_hr_recruitment_stages(request):
    with connection.cursor() as cursor:
        query = """select id as stage_id,name as stage_name from hr_recruitment_stage"""
        cursor.execute(query)
        mycheck = [dict(line) for line in
                   [zip([column[0] for column in cursor.description], row) for row in cursor.fetchall()]]
        cursor.close()
        return JsonResponse(mycheck, safe=False)


@api_view(["GET"])
def get_qualifications(request):
    with connection.cursor() as cursor:
        query = """SELECT DISTINCT qualification FROM hr_applicant ORDER BY qualification"""
        cursor.execute(query)

        mycheck = [dict(line) for line in
                   [zip([column[0] for column in cursor.description], row) for row in cursor.fetchall()]]

        return JsonResponse(mycheck, safe=False)

@api_view(['GET'])
def get_country_lists(request):
    search = request.GET.get('search', '').strip()

    query = "SELECT id, name, code FROM res_country"
    params = []

    if search:
        query += " WHERE name ILIKE %s"
        params.append(f"%{search}%")

    query += " ORDER BY name"

    with connection.cursor() as cursor:
        cursor.execute(query, params)
        rows = cursor.fetchall()

    countries = [
        {
            "country_id": r[0],
            "country_name": r[1],
            "country_code": r[2],
        }
        for r in rows
    ]

    return Response({"status": True, "data": countries})

@api_view(["GET"])
def get_job_type(request):
    mycheck = [{'value':'domestic_job','label':'Domestic Job'},{'value':'abroad_job','label':'Abroad Job'}]
    return JsonResponse(mycheck, safe=False)
def clean_value(val, default=""):
    if val in [None, "", "undefined", "null"]:
        return default
    return val

@api_view(["POST"])
def create_job_position(request):
    data = request.data

    name = data.get("name")
    description = clean_value(data.get("description", ""))
    salary = clean_value(data.get("salary", ""))
    salary_type = clean_value(data.get("salary_type", ""))
    age_limit = clean_value(data.get("age_limit", ""))
    experience_required = clean_value(data.get("experience_required", ""))
    work_location = clean_value(data.get("work_location", ""))
    responsibilities = clean_value(data.get("responsibilities", ""))
    requirements = clean_value(data.get("requirements", ""))
    benefits = clean_value(data.get("benefits", ""))
    manpower_consultants = clean_value(data.get("manpower_consultants", ""))
    company_id = data.get("company_id")
    user_id = clean_value(data.get("user_id",''))
    no_of_recruitment = data.get("no_of_recruitment", 1)
    job_type = data.get("job_type", 'domestic_job')
    country_id = data.get("country_id", None)
    gender = clean_value(data.get("gender", ''))
    qualification = clean_value(data.get("qualification", ''))
    phone_number = clean_value(data.get("phone_number", ''))
    working_hours = clean_value(data.get("working_hours", ''))
    role_id = data.get("role_id", None)
    skill_ids = data.get("skill_ids")
    l = data.get("languages")
    lang = l if l != 'undefined' else []

    # ✅ handle JSON string
    if skill_ids:
        if isinstance(skill_ids, str):
            skill_ids = json.loads(skill_ids)  # 👉 [1,3,78]
    else:
        skill_ids = []

    video_file = request.FILES.get("video")

    video_base64 = None
    video_filename = None

    if video_file:
        # ⚠️ IMPORTANT: read safely
        video_base64 = base64.b64encode(video_file.read()).decode('utf-8')
        video_filename = video_file.name

    if not name or not company_id:
        return JsonResponse(
            {"status": "error", "message": "Name and company_id required"},
            status=400
        )

    # 1️⃣ Authenticate
    common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")
    uid = common.authenticate(odoo_db, odoo_username, odoo_password, {})

    if not uid:
        return JsonResponse(
            {"status": "error", "message": "Odoo Authentication Failed"},
            status=500
        )

    models = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/object")

    if job_type == "abroad_job":

        if not country_id:
            return JsonResponse(
                {
                    "status": "error",
                    "message": "country_id is required for abroad jobs"
                },
                status=400
            )

        try:
            country_id = int(country_id)
        except (ValueError, TypeError):
            return JsonResponse(
                {
                    "status": "error",
                    "message": "Invalid country_id"
                },
                status=400
            )

        country = models.execute_kw(
            odoo_db,
            uid,
            odoo_password,
            "res.country",
            "read",
            [[country_id]],
            {
                "fields": ["id", "name", "code"]
            }
        )

        if not country:
            return JsonResponse(
                {
                    "status": "error",
                    "message": "Selected country does not exist"
                },
                status=400
            )

        if (country[0].get("code") or "").upper() == "IN":
            return JsonResponse(
                {
                    "status": "error",
                    "message": "India cannot be selected for an abroad job"
                },
                status=400
            )

    subscription_rec = ''
    if user_id:
        with connection.cursor() as cursor:
            query = """select sd.id,sd.used_job_credits,sd.job_credits 
                        from subscribed_details sd left join subscription_plan sp on sp.id=sd.plan_id 
                        where sd.user_id=%s and sp.plan_type in ('job_posting','bundle') and 
                        sd.used_job_credits < sd.job_credits and sd.expiry_date >= CURRENT_DATE AND 
                        sd.status = 'active' and sd.payment_status='paid'"""
            cursor.execute(query,[user_id])
            rec = cursor.fetchone()
            if not rec:
                return JsonResponse(
                    {"status": "error", "message": "You cannot create a job post. Please check your subscription or available job credits."},
                    status=500
                )
            subscription_rec = rec

    with connection.cursor() as cursor:
        cursor.execute("""
            SELECT id FROM res_company
            WHERE REPLACE(REPLACE(LOWER(name), '-', ''), ' ', '') NOT LIKE %s
            AND REPLACE(REPLACE(LOWER(name), '-', ''), ' ', '') NOT LIKE %s
            LIMIT 1
        """, ('%macademy%', '%bluemazdoor%'))
        com = cursor.fetchone()
        print(com)
        if com and not company_id:
            company_id = com[0]
    print(company_id)

    # 2️⃣ Read company (partner_id)
    company = models.execute_kw(
        odoo_db, uid, odoo_password,
        'res.company', 'read',
        [[int(company_id)]],
        {'fields': ['partner_id','name']}
    )

    if not company:
        return JsonResponse(
            {"status": "error", "message": "Company does not exist!"},
            status=404
        )

    partner_id = company[0]['partner_id'][0]
    manpower_consultants = company[0]['name'] if not manpower_consultants else manpower_consultants

    address_id = partner_id

    if job_type == "abroad_job":

        address_id = models.execute_kw(
            odoo_db,
            uid,
            odoo_password,
            "res.partner",
            "create",
            [{
                "name": name,
                "country_id": country_id,
                "parent_id": partner_id,
                "type": "other",
            }]
        )

    # 3️⃣ Get hr.applicant model id
    model_ids = models.execute_kw(
        odoo_db, uid, odoo_password,
        'ir.model', 'search',
        [[('model', '=', 'hr.applicant')]],
        {'limit': 1}
    )

    if not model_ids:
        return JsonResponse(
            {"status": "error", "message": "hr.applicant model not found"},
            status=500
        )

    applicant_model_id = model_ids[0]

    # 4️⃣ Create mail.alias (required)
    alias_name = f"job_{company_id}_{name.lower().replace(' ', '_')}"

    alias_id = models.execute_kw(
        odoo_db, uid, odoo_password,
        'mail.alias', 'create',
        [{
            'name': f'Job {name}',
            'alias_name': alias_name,
            'alias_model_id': applicant_model_id,
        }]
    )

    # 5️⃣ Create job position (ORM-safe)
    job_data = {
        'name': name,
        'description': description,
        'company_id': int(company_id),
        'state': 'recruit',
        'alias_id': alias_id,
        'address_id': address_id,
        'no_of_recruitment': no_of_recruitment,
        'job_type': job_type,
        'benefits': benefits,
        'requirements': requirements,
        'experience_required': experience_required,
        'age_limit': age_limit,
        'salary': salary,
        'salary_type': salary_type,
        'country_id': int(country_id) if country_id != 'undefined' else '',
        'language': lang,
        'work_location': work_location,
        'manpower_consultants': manpower_consultants,
        'responsibilities': responsibilities,
        'qualification': qualification,
        'gender': gender if gender != 'undefined' else '','working_hours':working_hours,'phone_number':phone_number
    }

    if role_id:  
        job_data['job_role_id'] = role_id
    if user_id:
        job_data['create_uid'] = int(user_id)
        job_data['hr_responsible_id'] = int(user_id)
    if skill_ids:
        job_data['job_skill_ids'] = [(6,0,skill_ids)]

    if video_base64:
        job_data['job_video'] = video_base64
        job_data['job_video_filename'] = video_filename

    job_id = models.execute_kw(
        odoo_db, uid, odoo_password,
        'hr.job', 'create',
        [job_data]
    )
    if user_id:
        with connection.cursor() as cursor:
            cursor.execute("""update hr_job set create_uid=%s where id=%s""",[user_id,job_id])
    if subscription_rec:
        with connection.cursor() as cursor:
            used_job_credits = int(subscription_rec[1] or 0)+1
            balance_job_credits =int(subscription_rec[2]) - int(used_job_credits)
            cursor.execute("""update subscribed_details set used_job_credits=%s,balance_job_credits=%s
                        where id=%s""",[used_job_credits,balance_job_credits,subscription_rec[0]])

    return JsonResponse({
        "status": "success",
        "message": "Job created successfully",
        "job_id": job_id
    })


@api_view(["POST"])
def create_quick_job_position(request):
    data = request.data

    phone_number = data.get("phone_number")
    company_id = clean_value(data.get("company_id"))
    no_of_recruitment = 1
    job_type = 'domestic_job'
    user_id = clean_value(data.get("user_id", ''))

    video_file = request.FILES.get("video")

    video_base64 = None
    video_filename = None

    if video_file:
        video_base64 = base64.b64encode(video_file.read()).decode('utf-8')
        video_filename = video_file.name

    if not phone_number:
        return JsonResponse(
            {"status": "error", "message": "phone_number is required"},
            status=400
        )

    common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")
    uid = common.authenticate(odoo_db, odoo_username, odoo_password, {})

    if not uid:
        return JsonResponse(
            {"status": "error", "message": "Odoo Authentication Failed"},
            status=500
        )

    models = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/object")
    subscription_rec = ''
    if user_id:
        with connection.cursor() as cursor:
            query = """select sd.id,sd.used_job_credits,sd.job_credits 
                            from subscribed_details sd left join subscription_plan sp on sp.id=sd.plan_id 
                            where sd.user_id=%s and sp.plan_type in ('job_posting','bundle') and 
                            sd.used_job_credits < sd.job_credits and sd.expiry_date >= CURRENT_DATE AND 
                            sd.status = 'active' and sd.payment_status='paid'"""
            cursor.execute(query, [user_id])
            rec = cursor.fetchone()
            if not rec:
                return JsonResponse(
                    {"status": "error",
                     "message": "You cannot create a job post. Please check your subscription or available job credits."},
                    status=500
                )
            subscription_rec = rec
    if not user_id:
        existing_user = models.execute_kw(odoo_db, uid, odoo_password,
                                          'res.users', 'search', [[['login', '=', phone_number]]], {'limit': 1})

        if existing_user:
            return JsonResponse(
                {"status": "error", "message": "Phone number already exists"},
                status=400
            )

        password = str(phone_number)
        email = f'{phone_number}@gmail.com'
        company_name_clean = phone_number.strip()
        company_vals = {"name": phone_number, "email": email, "phone": phone_number, }
        c_existing = models.execute_kw(odoo_db, uid, odoo_password, 'res.company', 'search',[[('name', 'ilike', company_name_clean)]],{'limit': 1})
        company_id =c_existing[0] if c_existing else models.execute_kw(odoo_db, uid, odoo_password,'res.company', 'create',[company_vals])
        print(company_id)

        user_vals = {
            "name": phone_number,
            "login": phone_number,
            "phone": phone_number,
            "email": email,
            "password": password,
            "company_id": company_id,  # HARD CODED
            "company_ids": [(4, company_id)]
        }

        user_id = models.execute_kw(odoo_db, uid, odoo_password, 'res.users', 'create', [user_vals])

        try:
            recruitment_officer = get_group('hr_recruitment.group_hr_recruitment_user', models, uid)
            recruitment_manager = get_group('hr_recruitment.group_hr_recruitment_manager', models, uid)

            # REMOVE Recruitment Officer
            if recruitment_officer:
                models.execute_kw(
                    odoo_db, uid, odoo_password,
                    'res.groups', 'write',
                    [[recruitment_officer], {'users': [(3, int(user_id))]}]
                )

            # REMOVE Recruitment Manager
            if recruitment_manager:
                models.execute_kw(
                    odoo_db, uid, odoo_password,
                    'res.groups', 'write',
                    [[recruitment_manager], {'users': [(4, int(user_id))]}]
                )

            print("User added to group successfully")

            user_data = models.execute_kw(
                odoo_db, uid, odoo_password,
                'res.users', 'search_read',
                [[('id', '=', int(user_id))]],
                {'fields': ['partner_id'], 'limit': 1}
            )

            partner_id = user_data[0]['partner_id'][0]
            print(partner_id)

            manager_vals = {
                "partner_id": partner_id, 'user_id': int(user_id),
                "company_type": 'current', "company_id": company_id
            }
            manager_id = models.execute_kw(odoo_db, uid, odoo_password, 'recruitment.manager', 'create', [manager_vals])
        except Exception as e:
            print(e)
            pass

    model_ids = models.execute_kw(
        odoo_db, uid, odoo_password,
        'ir.model', 'search',
        [[('model', '=', 'hr.applicant')]],
        {'limit': 1}
    )

    if not model_ids:
        return JsonResponse(
            {"status": "error", "message": "hr.applicant model not found"},
            status=500
        )

    applicant_model_id = model_ids[0]
    alias_name = f"job_{company_id}_{phone_number.lower().replace(' ', '_')}"

    alias_id = models.execute_kw(
        odoo_db,
        uid,
        odoo_password,
        'mail.alias',
        'create',
        [{
            'name': f'Job {phone_number}',
            'alias_name': alias_name,
            'alias_model_id': applicant_model_id,
        }]
    )

    partner_id = ''
    company_id = ''
    manpower_consultants = ''
    if user_id and user_id is not None:
        user_data = models.execute_kw(
            odoo_db, uid, odoo_password,
            'res.users', 'search_read',
            [[('id','=',int(user_id))]],  # make sure it's int
            {'fields': ['partner_id','company_id'], 'limit': 1}
        )
        print(user_data)
        if user_data:
            partner = user_data[0].get('partner_id')
            company = user_data[0].get('company_id')

            if partner:
                partner_id = partner[0]

            if company:
                company_id = company[0]
                manpower_consultants = company[1]
    print(manpower_consultants,partner_id,company_id)
    roles = models.execute_kw(
        odoo_db, uid, odoo_password,
        'hr.role', 'search_read',
        [[('name', 'ilike', 'accountant')]],
        {'fields': ['id', 'name'], 'limit': 1}
    )

    skills = models.execute_kw(
        odoo_db, uid, odoo_password,
        'job_seeker_skill_master', 'search_read',
        [[('name', 'ilike', 'account')]],
        {'fields': ['id', 'name'], 'limit': 1}
    )

    if not roles:
        return JsonResponse({
            "status": "error",
            "message": "Role not found"
        }, status=400)

    if not skills:
        return JsonResponse({
            "status": "error",
            "message": "Skill not found"
        }, status=400)
    
    job_data = {
        'name': 'Accountant',
        'company_id': company_id,
        'state': 'recruit',
        'alias_id': alias_id,
        'address_id': partner_id,
        'no_of_recruitment': no_of_recruitment,
        'job_type': job_type,
        'phone_number': phone_number,
        'manpower_consultants': manpower_consultants if manpower_consultants else ''
    }

    if user_id:
        job_data['create_uid'] = int(user_id)
        job_data['hr_responsible_id'] = int(user_id)
    if skills and roles:
        job_data['job_role_id'] = roles[0]['id']
        skill_ids = [skill['id'] for skill in skills]
        job_data['job_skill_ids'] = [(6, 0, skill_ids)]


    if video_base64:
        job_data['job_video_filename'] = video_filename

    job_id = models.execute_kw(
        odoo_db, uid, odoo_password,
        'hr.job', 'create',
        [job_data]
    )
    if user_id:
        with connection.cursor() as cursor:
            cursor.execute("""update hr_job set create_uid=%s where id=%s""",[user_id,job_id])
    if subscription_rec:
        with connection.cursor() as cursor:
            used_job_credits = int(subscription_rec[1] or 0)+1
            balance_job_credits = int(subscription_rec[2]) - int(used_job_credits)
            cursor.execute("""update subscribed_details set used_job_credits=%s,balance_job_credits=%s
                                    where id=%s""", [used_job_credits, balance_job_credits, subscription_rec[0]])


    if video_base64 and job_id:
        mimetype = video_file.content_type if video_file else 'video/webm'
        with connection.cursor() as cursor:
            cursor.execute("""
                INSERT INTO ir_attachment
                    (name, datas_fname, res_model, res_id, type, mimetype, db_datas, res_name)
                VALUES 
                    (%s, %s, %s, %s, 'binary', %s, %s, %s)
            """, (
                'job_video',
                video_filename,
                'hr.job',
                job_id,
                mimetype,
                video_base64,
                'Accountant'
            ))
        print(f"✅ Video stored in ir_attachment db_datas for job_id: {job_id}")

    # Auto-trigger transcription for the newly created job
    transcribe_data = None
    if video_base64 and job_id:
        print(f"\n🎙️ Auto-triggering transcription for job_id: {job_id}...")
        try:
            from django.test import RequestFactory
            from django.middleware.csrf import get_token
            # ✅ Get real CSRF token from the incoming request
            csrf_token = get_token(request)
            factory = RequestFactory()
            fake_request = factory.post(
                '/api/transcribe-job-description/',
                data={'job_id': str(job_id)},
            )
            fake_request.META['HTTP_X_CSRFTOKEN'] = csrf_token
            fake_request.META['HTTP_COOKIE'] = request.META.get('HTTP_COOKIE', '')
            fake_request.user = request.user
            transcribe_response = transcribe_job_description(fake_request)
            transcribe_data = transcribe_response.data
            print(f"✅ Transcription response: {transcribe_data}")
        except Exception as te:
            print(f"⚠️ Transcription failed but job was created: {str(te)}")
            transcribe_data = {"success": False, "message": str(te)}


        #-------------------------------------------------------------------------------------#
        #-------------------------Function call for job_id with OCR process using  process resume function------------#
        #-------------------------------------------------------------------------------------#
        # ✅ Auto-trigger job field extraction after transcription
        print(f"\n🚀 Auto-triggering job field extraction for job_id: {job_id}...")
        job_extraction_status = None
        try:
            from resume_api.views import ResumeProcessAPIView
            view_instance = ResumeProcessAPIView()
            extraction_response = view_instance._process_by_job_id(request, int(job_id))
            if extraction_response.data.get("status") == "success":
                job_extraction_status = "Fields extracted and stored successfully"
            else:
                job_extraction_status = f"Extraction failed: {extraction_response.data.get('message', 'Unknown error')}"
            print(f"✅ Job field extraction response: {extraction_response.data}")
        except Exception as je:
            job_extraction_status = f"Extraction failed: {str(je)}"
            print(f"⚠️ Job field extraction failed but job was created: {str(je)}")

        #-------------------------------------------------------------------------------------#
        #-------------------------Function call for resume generation using job_id------------#
        #-------------------------------------------------------------------------------------#
        # ✅ Auto-generate professional Job Description PDF
        print(f"\n📄 Auto-generating professional Job Description PDF for job_id: {job_id}...")
        job_pdf_status = None
        try:
            generate_job_pdf_from_text(int(job_id), get_next_pdf_number())
            job_pdf_status = "Professional Job Description PDF generated and stored successfully"
        except Exception as jp:
            job_pdf_status = f"Job PDF generation failed: {str(jp)}"
            print(f"⚠️ Job PDF generation failed but job was created: {str(jp)}")

    return JsonResponse({
        "status": "success",
        "message": "Job created successfully",
        "job_id": job_id,
        "phone_number": phone_number,
        "password": str(phone_number),
        "transcription": {
            "status": "Extracted and stored successfully" if transcribe_data and transcribe_data.get("success") else "Transcription failed",
            "pdf_filename": transcribe_data.get("pdf_filename") if transcribe_data else None,
            "attachment_id": transcribe_data.get("attachment_id") if transcribe_data else None,
        } if transcribe_data else None,
        "job_field_extraction": job_extraction_status,
        "job_pdf_generation": job_pdf_status
    })


@api_view(["POST"])
def update_job_position(request):
    data = request.data

    job_id = data.get("job_id")
    skill_ids = data.get("skill_ids")
    languages = json.loads(data.get("languages", "[]"))
    lang = ",".join(languages)
    # ✅ handle JSON string
    if skill_ids:
        if isinstance(skill_ids, str):
            skill_ids = json.loads(skill_ids)  # 👉 [1,3,78]
    else:
        skill_ids = []

    video_file = request.FILES.get("video")

    video_base64 = None
    video_filename = None

    if video_file:
        # ⚠️ IMPORTANT: read safely
        video_base64 = base64.b64encode(video_file.read()).decode('utf-8')
        video_filename = video_file.name

    if not job_id:
        return JsonResponse(
            {"status": "error", "message": "Job id required"},
            status=400
        )

    # 1️⃣ Authenticate
    common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")
    uid = common.authenticate(odoo_db, odoo_username, odoo_password, {})

    if not uid:
        return JsonResponse(
            {"status": "error", "message": "Odoo Authentication Failed"},
            status=500
        )

    models = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/object")

    fields = {
        "name": data.get("name"),
        "description": clean_value(data.get("description")),
        "no_of_recruitment": clean_value(data.get("no_of_recruitment")),
        "job_type": clean_value(data.get("job_type")),
        "salary": clean_value(data.get("salary")),
        "country_id": clean_value(data.get("country_id")),
        "salary_type": clean_value(data.get("salary_type")),
        "language": lang,
        "age_limit": clean_value(data.get("age_limit")),
        "experience_required": clean_value(data.get("experience_required")),
        "work_location": clean_value(data.get("work_location")),
        "responsibilities": clean_value(data.get("responsibilities")),
        "requirements": clean_value(data.get("requirements")),
        "benefits": clean_value(data.get("benefits")),
        "manpower_consultants": clean_value(data.get("manpower_consultants")),
        "gender": clean_value(data.get("gender")),
        "qualification": clean_value(data.get("qualification")),
        "job_role_id": clean_value(data.get("role_id")),
        "phone_number": clean_value(data.get("phone_number")),
        "working_hours": clean_value(data.get("working_hours")),
    }

    update_fields = []
    update_values = []

    for column, value in fields.items():
        if value not in [None, ""]:
            update_fields.append(f"{column}=%s")
            update_values.append(value)

    if not update_fields:
        return JsonResponse(
            {"status": "error", "message": "No fields provided for update"},
            status=400
        )

    query = f"""
        UPDATE hr_job
        SET {', '.join(update_fields)}
        WHERE id=%s
    """

    update_values.append(job_id)

    with connection.cursor() as cursor:
        cursor.execute(query, update_values)

    if skill_ids != []:
        models.execute_kw(
            odoo_db, uid, odoo_password,
            'hr.job', 'write',
            [[int(job_id)], {
                'job_skill_ids': [(6, 0, skill_ids)]
            }]
        )

    if video_base64:
        models.execute_kw(
            odoo_db, uid, odoo_password,
            'hr.job', 'write',
            [[int(job_id)], {
                'job_video': video_base64,'job_video_filename':video_filename
            }]
        )

    return JsonResponse({
        "status": "success",
        "message": "Job updated successfully"
    })


@api_view(["POST"])
def register_job_seeker(request):
    try:
        name = request.POST.get("name")
        phone = request.POST.get("phone")
        email = request.POST.get("email")
        job_id = _parse_job_id_from_post(request)
        skills = request.POST.get("skills")
        resume = request.FILES.get("resume")
        role_ids = _parse_job_role_ids_from_post(request)
        location = request.POST.get("location")
        company_id = request.POST.get("company_id",'')
        applicant_image = request.FILES.get("applicant_image")

        common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")
        uid = common.authenticate(odoo_db, odoo_username, odoo_password, {})

        if not uid:
            return JsonResponse(
                {"status": "error", "message": "Odoo Authentication Failed"},
                status=500
            )

        models = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/object")

        existing_user = models.execute_kw(odoo_db, uid, odoo_password,
            'res.users', 'search',[[['login', '=', phone]]], {'limit': 1})

        if existing_user:
            return JsonResponse(
                {"status": "error", "message": "Phone number already exists"},
                status=400
            )

        partner_id = models.execute_kw(
            odoo_db, uid, odoo_password,
            'res.partner', 'create',
            [{
                'name': name,
                'phone': phone,
                'email': email,'is_job_seeker':True
            }]
        )

        portal_group = models.execute_kw(
            odoo_db, uid, odoo_password,
            'ir.model.data', 'xmlid_to_res_id',
            ['base.group_portal']
        )
        job_seeker_group = models.execute_kw(
            odoo_db, uid, odoo_password,
            'ir.model.data', 'xmlid_to_res_id',
            ['job_seekers.group_job_seeker']
        )
        password = str(name)+'@123'
        user_vals = {
                'name': name,
                'login': phone,
                'partner_id': partner_id,
                'groups_id': [(6, 0, [portal_group,job_seeker_group])],
                "password": password,
            }
        if company_id:
            user_vals['company_id'] = int(company_id)
            user_vals['company_ids'] = [(4,int(company_id))]
        user_id = models.execute_kw(
            odoo_db, uid, odoo_password,
            'res.users', 'create',
            [user_vals]
        )
        models.execute_kw(
            odoo_db, uid, odoo_password,
            'res.partner', 'write',
            [[partner_id], {'user_id': user_id}]
        )

        applicant_vals = {
            'name': name,
            'partner_id': partner_id,
            'email_from': email,
            'partner_phone': phone,
        }

        if location:
            applicant_vals['location'] = location

        if job_id is not None:
            applicant_vals['job_id'] = job_id

        if company_id is not None:
            applicant_vals['company_id'] = company_id

        if skills:
            skill_ids = json.loads(skills)
            applicant_vals['skill_ids'] = [(6, 0, skill_ids)]

        with connection.cursor() as cursor:

            # 1️⃣ Get or Create "Shortlisted" Stage
            stage_query = """
                SELECT id FROM hr_recruitment_stage
                WHERE LOWER(name) = LOWER(%s)
                LIMIT 1
            """
            cursor.execute(stage_query, ["Applied"])
            stage = cursor.fetchone()

            if not stage:
                insert_stage_query = """
                    INSERT INTO hr_recruitment_stage (name, create_date)
                    VALUES (%s, %s)
                    RETURNING id
                """
                cursor.execute(insert_stage_query, [
                    "Applied",
                    timezone.now()
                ])
                stage_id = cursor.fetchone()[0]
                applicant_vals['stage_id'] = stage_id
            else:
                stage_id = stage[0]
                applicant_vals['stage_id'] = stage_id
        applicant_id = models.execute_kw(
            odoo_db, uid, odoo_password,
            'hr.applicant', 'create',
            [applicant_vals]
        )
        if applicant_image:
            image_data = base64.b64encode(applicant_image.read()).decode("utf-8")

            models.execute_kw(
                odoo_db, uid, odoo_password,
                'hr.applicant', 'write',
                [[applicant_id], {
                    'applicant_image': image_data
                }]
            )

        from django.utils import timezone
        now = timezone.now()

        applied_job_ids = []

        # If only job post was selected, inherit role from hr_job.job_role_id
        if job_id is not None and not role_ids:
            with connection.cursor() as cursor:
                cursor.execute(
                    "SELECT job_role_id FROM hr_job WHERE id = %s LIMIT 1",
                    [job_id],
                )
                row = cursor.fetchone()
                if row and row[0] is not None:
                    role_ids = [int(row[0])]

        if job_id is not None and role_ids:
            with connection.cursor() as cursor:
                for rid in role_ids:
                    cursor.execute(
                        """
                        INSERT INTO applied_jobs
                        (applicant_id, job_id, job_role_id, stage_id,
                        create_uid, create_date, write_uid, write_date)
                        VALUES (%s, %s, %s, %s, 1, %s, 1, %s)
                        RETURNING id
                        """,
                        [applicant_id, job_id, rid, stage_id, now, now],
                    )
                    applied_job_ids.append(cursor.fetchone()[0])

        if resume:
            import tempfile

            # Read file bytes once
            raw_data = resume.read()
            resume_data_b64 = base64.b64encode(raw_data).decode("utf-8")

            # Build naming pattern using applicant name + id
            safe_name = (name or "").strip().replace(" ", "_") or "resume"
            original_name = f"{safe_name}_original_resume_{applicant_id}"
            masked_name = f"{safe_name}_masked_{applicant_id}"

            # Detect file type using magic bytes (more reliable than frontend mimeType)
            magic = raw_data[:4]
            is_pdf = magic == b"%PDF"
            is_docx = magic == b"PK\x03\x04"  # DOCX is a ZIP container

            content_type = getattr(resume, "content_type", "") or ""
            inferred_is_pdf = is_pdf or content_type == "application/pdf"
            inferred_is_docx = is_docx or (
                content_type
                in [
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    "application/docx",
                ]
            )

            input_suffix = ".pdf" if inferred_is_pdf else (".docx" if inferred_is_docx else ".bin")
            temp_input = tempfile.NamedTemporaryFile(delete=False, suffix=input_suffix)
            try:
                temp_input.write(raw_data)
                temp_input.flush()
                temp_input.close()

                bm_code = str(applicant_id)  # used as label text in masked resume

                # ===== Mask resume using the same logic as `api/process-resume/` =====
                masked_data_b64 = resume_data_b64  # fallback only if masking fails
                masked_mimetype = content_type or ("application/pdf" if inferred_is_pdf else "application/octet-stream")

                masked_path = None
                try:
                    if inferred_is_pdf:
                        from resume_api.views import create_masked_pdf

                        masked_path = create_masked_pdf(
                            original_pdf_path=temp_input.name,
                            candidate_name=name,
                            bm_code=bm_code,
                        )
                        masked_mimetype = "application/pdf"
                    elif inferred_is_docx:
                        from resume_api.views import create_masked_docx

                        masked_path = create_masked_docx(
                            original_docx_path=temp_input.name,
                            candidate_name=name,
                            bm_code=bm_code,
                        )
                        masked_mimetype = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    else:
                        masked_path = None

                    if masked_path and os.path.exists(masked_path):
                        with open(masked_path, "rb") as f_masked:
                            masked_bytes = f_masked.read()
                        masked_data_b64 = base64.b64encode(masked_bytes).decode("utf-8")
                except Exception as mask_err:
                    # If masking fails for any reason, we still store original bytes as masked bytes
                    # (so application submission doesn't fail).
                    print(f"[register_job_seeker] Masking failed: {mask_err}")
                    masked_data_b64 = resume_data_b64

                # Store original resume
                models.execute_kw(
                    odoo_db,
                    uid,
                    odoo_password,
                    "ir.attachment",
                    "create",
                    [
                        {
                            "name": original_name,
                            "datas": resume_data_b64,
                            "res_model": "hr.applicant",
                            "res_id": applicant_id,
                            "type": "binary",
                            "mimetype": content_type or masked_mimetype,
                        }
                    ],
                )

                # Store masked resume
                models.execute_kw(
                    odoo_db,
                    uid,
                    odoo_password,
                    "ir.attachment",
                    "create",
                    [
                        {
                            "name": masked_name,
                            "datas": masked_data_b64,
                            "res_model": "hr.applicant",
                            "res_id": applicant_id,
                            "type": "binary",
                            "mimetype": masked_mimetype,
                        }
                    ],
                )
            finally:
                try:
                    if temp_input and os.path.exists(temp_input.name):
                        os.unlink(temp_input.name)
                except Exception:
                    pass
                try:
                    # Remove masked temp file if we created one
                    if masked_path and os.path.exists(masked_path):
                        os.unlink(masked_path)
                except Exception:
                    pass

        return JsonResponse({
            "status": "success",
            "message": "Application submitted successfully",'phone_no':phone,'password':password
        })

    except Exception as e:
        return JsonResponse(
            {"status": "error", "message": str(e)},
            status=500
        )


from django.db.models import Q
@api_view(['GET'])
def getJobSeekerProfile(request):
    user_id = request.GET.get('user_id')

    with connection.cursor() as cursor:
        query = """select A.id as user_id,B.name as user_name,E.name as role,
                E.id as role_id,B.phone,B.email,A.login as login_user_id,G.id as company_id,
                G.name as company_name,B.id as partner_id
            from res_users A
            left join res_partner B on A.partner_id=B.id
            left join res_groups_users_rel D on A.id=D.uid
            left join res_groups E on E.id=D.gid
            JOIN ir_module_category H ON H.id = E.category_id 
            left join res_company G on G.id=A.company_id 
            where  H.name='Recruitment' and E.name='Job Seeker' and B.is_job_seeker=True and A.id=%s """
        cursor.execute(query,[user_id])
        columns = [column[0] for column in cursor.description]
        mycheck = [dict(zip(columns, row)) for row in cursor.fetchall()]
        # Fetch status and meet_status from register_livesession
        sessions = LiveSessionJobs.objects.filter(livesession__user_id=user_id,alert_sent='f')
        for session in sessions:
            if session.scheduled_at:
                print('scheduled time = ',session.scheduled_at - timedelta(hours=5, minutes=30) ,'current datetime = ', timezone.localtime())
                if session.scheduled_at - timedelta(hours=5, minutes=30)  <= timezone.localtime():
                    session.meet_status = "started"
                    session.save(update_fields=["meet_status"])
        cursor.execute("""
            SELECT A.status, B.meet_status,B.job_id as applied_job_id,B.scheduled_at
            FROM register_livesession A left join register_livesessionjobs B on A.id=B.livesession_id and B.meet_status = 'started'
            WHERE A.user_id = %s
            ORDER BY B.scheduled_at ASC
            LIMIT 1
        """, [user_id])

        live_session = cursor.fetchone()

        status = None
        meet_status = None
        applied_job_id = None

        if live_session:
            status = live_session[0]
            meet_status = live_session[1]
            applied_job_id = live_session[2]
        for item in mycheck:
            item["status"] = status
            item["meet_status"] = meet_status
            item["applied_job_id"] = applied_job_id

        return JsonResponse(mycheck, safe=False)
        # print(mycheck)
        # return JsonResponse(mycheck, safe=False)


@api_view(['GET'])
def getApplicationsByJobSeeker(request):
    partner_id = request.GET.get('partner_id', '')
    stage_id = request.GET.get('stage_id', '')
    job_id = request.GET.get('job_id', '')

    with connection.cursor() as cursor:
        query = """
            SELECT
                ia.id as attachment_id,
                ia.name as attachment_name,
                ia.mimetype,
                ha.name as applicant_name,
                ha.email_from,
                ha.partner_phone,
                ha.partner_mobile,
                ha.qualification,
                ha.address,
                ha.id as applicant_id,
                s.name as stage_name,
                s.id as stage_id,
                hj.name as applied_job_name,
                hj.id as applied_job_id,
                hr.id AS role_id,
                hr.name AS role_name,jf.name as job_fair_name,
                jf.id as job_fair_id,jf.date_start,jf.date_end,history.reason,aj.match_score
            FROM hr_applicant ha
            LEFT JOIN ir_attachment ia
                ON ia.res_id = ha.id
                AND ia.res_model = 'hr.applicant'
                AND ia.name NOT ILIKE %s
            LEFT JOIN applied_jobs aj
                ON aj.applicant_id = ha.id
            LEFT JOIN hr_recruitment_stage s
                ON s.id = aj.stage_id
            LEFT JOIN hr_job hj
                ON hj.id = aj.job_id
            LEFT JOIN hr_role hr
                ON hr.id = hj.job_role_id
            LEFT JOIN job_fair jf ON jf.id = hj.job_fair_id and jf.mode='online' AND NOW() BETWEEN jf.date_start AND jf.date_end
            left join hr_applicant_status_history history on history.applied_job_id = aj.id and history.stage_id=aj.stage_id
        """

        params = ['%masked%']
        conditions = []

        if partner_id:
            conditions.append("ha.partner_id = %s")
            params.append(partner_id)

        if stage_id:
            conditions.append("aj.stage_id = %s")
            params.append(stage_id)
        if job_id:
            conditions.append("hj.id = %s")
            params.append(job_id)

        if conditions:
            query += " WHERE " + " AND ".join(conditions)

        cursor.execute(query, params)

        rows = cursor.fetchall()
        applicant_map = {}
        seen_attachments = {}  # track (map_key, attachment_id) to avoid duplicates

        for r in rows:
            applicant_id = r[9]
            applied_job_id = r[13]
            map_key = (applicant_id, applied_job_id)  # unique per applicant+job combo

            if map_key not in applicant_map:

                # Shortlisted details
                query2 = """
                    SELECT
                        A.id as shortlisted_id,
                        A.shortlisted_datetime,
                        C.name as shortlisted_by
                    FROM shortlisted_details A
                    LEFT JOIN res_users B
                        ON B.id = A.shortlisted_by
                    LEFT JOIN res_partner C
                        ON C.id = B.partner_id
                    WHERE A.applicant_id = %s
                """

                cursor.execute(query2, [applicant_id])

                columns = [col[0] for col in cursor.description]
                rows2 = cursor.fetchall()

                shortlisted_data = [
                    dict(zip(columns, row))
                    for row in rows2
                ]

                # Fetch latest live session status
                query3 = """
                    SELECT A.status, B.meet_status, B.room_name,B.scheduled_at,B.interview_type
                    FROM register_livesession A left join register_livesessionjobs B on A.id=B.livesession_id
                    WHERE A.applicant_id = %s and B.job_id=%s
                    ORDER BY B.id DESC
                    LIMIT 1
                """

                cursor.execute(query3, [applicant_id,applied_job_id])

                live_session = cursor.fetchone()

                status = None
                meet_status = None
                room_name = None
                interview_type = None
                scheduled_at = None

                if live_session:
                    status = live_session[0]
                    meet_status = live_session[1]
                    room_name = live_session[2]
                    scheduled_at = timezone.localtime(live_session[3]) if live_session and live_session[3] else None
                    interview_type = live_session[4]

                cursor.execute("""select ce.id as event_id,ce.start,ce.stop,ce.name AS interview_title,
                        ce.preferred_datetime_status,ce.write_uid 
                        from calendar_event ce 
                        left JOIN calendar_event_res_partner_rel cp_rel ON cp_rel.calendar_event_id = ce.id
                        left JOIN res_partner rp ON cp_rel.res_partner_id = rp.id
                        left JOIN hr_applicant ha ON ha.partner_id = rp.id
                        left JOIN hr_job hj ON hj.id = ce.job_post_id
                        where ha.id=%s and hj.id=%s
                """,[applicant_id,applied_job_id])
                event = cursor.fetchone()
                print(event)
                applicant_map[map_key] = {
                    "attachments": [],
                    "applicant_name": r[3],
                    "email": r[4],
                    "phone": r[5],
                    "mobile": r[6],
                    "qualification": r[7],
                    "address": r[8],
                    "shortlisted_details": shortlisted_data,
                    "shortlisted_data": shortlisted_data,
                    "applicant_id": applicant_id,
                    "stage_name": r[10],
                    "stage_id": r[11],
                    "applied_job_name": r[12],
                    "applied_job_id": applied_job_id,
                    "role_id": r[14],
                    "role_name": r[15],
                    "job_fair_name": r[16],
                    "job_fair_id": r[17],
                    "date_start": r[18],
                    "date_end": r[19],
                    "reason": r[20],
                    "match_score": r[21],

                    "event_id":event[0] if event else '',
                    "event_start":event[1]+ timedelta(hours=5, minutes=30) if event else '',
                    "event_stop":event[2]+ timedelta(hours=5, minutes=30) if event else '',
                    "event_title":event[3] if event else '',
                    "preferred_datetime_status":event[4] if event else '',
                    "event_updated_by":event[5] if event else '',

                    "status": status,
                    "meet_status": meet_status,
                    "room_name": room_name,
                    "interview_type": interview_type,
                    "scheduled_at": scheduled_at.strftime("%Y-%m-%d %H:%M:%S") if scheduled_at else None
                }

            # Add attachment

            if r[0]:
                attach_key = (map_key, r[0])
                if attach_key not in seen_attachments:
                    seen_attachments[attach_key] = True
                    applicant_map[map_key]["attachments"].append({
                        "attachment_id": r[0],
                        "file_name": r[1],
                        "mimetype": r[2],
                        "url": f'{django_url}/view/resume?attachment_id={r[0]}',
                    })

        resumes = list(applicant_map.values())

        return JsonResponse(resumes, safe=False)


@api_view(['GET'])
def getApplicantById(request):
    applicant_id = request.GET.get('applicant_id', '')

    if not applicant_id:
        return JsonResponse({'error': 'Applicant ID is required'}, status=400)

    try:
        applicant_id = int(applicant_id)
    except ValueError:
        return JsonResponse({'error': 'Invalid applicant ID'}, status=422)

    with connection.cursor() as cursor:
        query = """
            SELECT
                ia.id as attachment_id,
                ia.name as attachment_name,
                ia.mimetype,
                ha.name as applicant_name, ha.email_from, ha.partner_phone, ha.partner_mobile,
                ha.qualification, ha.address,
                ha.id as applicant_id, s.name as stage_name, s.id as stage_id,
                hj.name as applied_job_name, hj.id as applied_job_id, ha.bm_code,ha.salary_expected,ha.id as applicant_id,
                ha.salary_expected_extra
            FROM hr_applicant ha
            LEFT JOIN ir_attachment ia ON ia.res_id = ha.id 
                AND ia.res_model = 'hr.applicant' 
                AND ia.name ILIKE %s
            LEFT JOIN hr_recruitment_stage s ON s.id = ha.stage_id
            LEFT JOIN hr_job hj ON hj.id = ha.job_id
            WHERE ha.id = %s
        """
        cursor.execute(query, ['%masked%', applicant_id])
        row = cursor.fetchone()

        if not row:
            return JsonResponse({'status': False, 'error': 'Applicant not found'}, status=404)

        return JsonResponse({
            "status": True,
            "applicant": {
                "attachment_id": row[0],
                "file_name": row[1],
                "mimetype": row[2],
                "applicant_name": row[3],
                "email": row[4],
                "phone": row[5],
                "mobile": row[6],
                "qualification": row[7],
                "address": row[8],
                "stage_name": row[10],
                "stage_id": row[11],
                "applied_job_name": row[12],
                "applied_job_id": row[13],
                "salary_expected": "".join(str(v) for v in [row[14], row[16]] if v),
                "applicant_id": row[15],
                "is_shortlisted": False,
            }
        })

@api_view(["GET"])
def get_job_details_by_job_id(request):
    job_id = request.GET.get("job_id", None)
    applicant_id = request.GET.get("applicant_id", None)

    if not job_id:
        return JsonResponse({"error": "job_id is required"}, status=400)

    with connection.cursor() as cursor:
        query = """
            SELECT 
                A.id AS job_id,
                A.name AS job_name,
                A.no_of_recruitment,
                A.description,
                C.id AS department_id,
                C.name AS department_name,
                B.street,
                B.street2,
                B.city,
                D.name AS country_name,
                E.name AS state_name,
                B.zip,
                rc.name AS company_name,
                rc.email AS company_email,
                rc.phone AS company_phone,
                FALSE AS is_edit,
                CASE 
                    WHEN %s IS NOT NULL AND EXISTS (
                        SELECT 1 FROM applied_jobs aj
                        WHERE aj.job_id = A.id 
                        AND aj.applicant_id = %s
                    )
                    THEN TRUE
                    ELSE FALSE
                END AS is_applied,
                A.state,
                A.job_type,
                A.salary,
                A.age_limit,
                A.experience_required,
                A.work_location,
                A.responsibilities,
                A.requirements,
                A.benefits,
                A.manpower_consultants,
                A.qualification,
                A.gender,
                
                hr.id AS role_id,
                hr.name AS role_name,
                A.phone_number,
                A.working_hours,
                jf.name as job_fair_name,
                jf.id as job_fair_id,
                jf.date_start,
                jf.date_end,A.salary_type,A.language
            FROM hr_job A
            LEFT JOIN res_partner B ON A.address_id = B.id
            LEFT JOIN hr_department C ON A.department_id = C.id
            LEFT JOIN res_country D ON B.country_id = D.id
            LEFT JOIN res_country_state E ON E.id = B.state_id
            LEFT JOIN res_company rc ON rc.id = A.company_id
            LEFT JOIN hr_role hr ON hr.id = A.job_role_id
            LEFT JOIN job_fair jf ON jf.id = A.job_fair_id 
                AND jf.mode='online' 
                AND NOW() BETWEEN jf.date_start AND jf.date_end
            WHERE A.id = %s
        """

        cursor.execute(query, [applicant_id, applicant_id, job_id])
        row = cursor.fetchone()

        if not row:
            return JsonResponse({"error": "Job not found"}, status=404)

        columns = [col[0] for col in cursor.description]
        job = dict(zip(columns, row))
        job["thumbnail"] = f"{django_url}/get_company_logo?company_id={job['job_id']}"

        cursor.execute(
            """SELECT id AS attachment_id, datas_fname AS job_video_filename
               FROM ir_attachment
               WHERE res_id = %s AND res_model = 'hr.job'
               AND mimetype LIKE %s
               ORDER BY id DESC LIMIT 1""",
            [job.get("job_id"), "video/%"],
        )
        attach = cursor.fetchone()
        job["job_video_url"] = None
        job["attachment_id"] = None
        job["job_video_filename"] = None
        if attach and attach[0]:
            job["job_video_url"] = f"{django_url}/get_job_video?attachment_id={attach[0]}"
            job["attachment_id"] = attach[0]
            job["job_video_filename"] = attach[1]
        job.pop("job_video", None)

        skill_details = []
        query2 = """select B.id,B.name from hr_job_skill_rel A left join job_seeker_skill_master B on A.skill_id=B.id 
                                where A.job_id=%s"""
        params = [job['job_id']]
        cursor.execute(query2, params)
        rec = cursor.fetchall()
        for r in rec:
            skill_details.append({'skill_id': r[0], 'skill_name': r[1]})
        job['skill_details'] = skill_details

        cursor.close()
        return JsonResponse(job, safe=False)


def notify_odoo_cache_clear(model_name, record_id):
    """Tell Odoo to reload a record it doesn't know about yet."""
    try:
        url = settings.ODOO["url"]
        db = settings.ODOO["db"]
        username = settings.ODOO["username"]
        password = settings.ODOO["password"]

        common = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/common")
        uid = common.authenticate(db, username, password, {})

        if uid:
            models = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/object")
            # Read the record through Odoo ORM — this forces Odoo to sync its cache
            models.execute_kw(db, uid, password, model_name, "read", [[record_id]])

    except Exception as e:
        print(f"notify_odoo_cache_clear warning: {e}")


@api_view(["POST"])
def submitJobSeekerDetailedApplicationAPI(request):
    try:
        # ===== 1. Extract form fields =====
        name = request.POST.get("name", "").strip()
        partner_phone = request.POST.get("partner_phone", "").strip()
        email_from = request.POST.get("email_from", "").strip()
        gender = request.POST.get("gender", "")
        date_of_birth = request.POST.get("date_of_birth", "")
        type_id = request.POST.get("type_id", "")
        qualification = request.POST.get("qualification", "")
        experience_level = request.POST.get("experience_level", "")
        experience = request.POST.get("experience", "")
        preferred_job_location_type = request.POST.get("preferred_job_location_type", "")
        address = request.POST.get("address", "")
        preferred_job_location = request.POST.get("preferred_job_location", "")
        available_to_join_weeks = request.POST.get("available_to_join_weeks", "")
        current_designation = request.POST.get("current_designation", "").strip()
        current_company = request.POST.get("current_company", "").strip()
        current_monthly_gross_salary = request.POST.get("current_monthly_gross_salary", "").strip()
        company_id = request.POST.get("company_id", "").strip()

        resume_file = request.FILES.get("resume")
        signature_filename = request.FILES.get("signature")
        applicant_image_file = request.FILES.get("applicant_image")

        # ===== 2. Parse job_role_ids =====
        job_role_ids_raw = request.POST.get("job_role_ids", "[]")
        try:
            job_role_ids_list = json.loads(job_role_ids_raw)
            if not isinstance(job_role_ids_list, list):
                raise ValueError("job_role_ids must be a JSON array")
            job_role_ids_list = [int(jid) for jid in job_role_ids_list]
        except (ValueError, TypeError) as e:
            return JsonResponse(
                {
                    "status": "error",
                    "message": f"Invalid job_role_ids format. Expected a JSON list like [1, 2, 3]. Error: {e}",
                },
                status=422,
            )
        role_salaries_raw = request.POST.get("role_salaries", "[]")
        language_proficiency_raw = request.POST.get(
            "language_proficiency", "[]"
        )

        try:
            role_salaries = json.loads(role_salaries_raw)
            language_proficiency = json.loads(language_proficiency_raw)

            if not isinstance(role_salaries, list):
                raise ValueError("role_salaries must be a JSON array")

            if not isinstance(language_proficiency, list):
                raise ValueError("language_proficiency must be a JSON array")

        except (ValueError, TypeError, json.JSONDecodeError) as e:
            return JsonResponse({
                "status": "error",
                "message": f"Invalid salary or language data: {e}"
            }, status=422)

        # ===== 3. Mandatory field validation =====
        if not name or not partner_phone or not email_from:
            return JsonResponse(
                {
                    "status": "error",
                    "message": "name, partner_phone, and email_from are required",
                },
                status=400,
            )

        # ===== 4. Check duplicate phone number in res_users =====
        with connection.cursor() as cursor:
            cursor.execute(
                "SELECT id FROM res_users WHERE login = %s LIMIT 1",
                [partner_phone],
            )
            if cursor.fetchone():
                return JsonResponse(
                    {"status": "error", "message": f"User with this Mobile Number '{partner_phone}' already exists. Please try with other Number"},
                    status=409,
                )

        # ===== 5. Authenticate with Odoo =====
        url = settings.ODOO["url"]
        db = settings.ODOO["db"]
        username = settings.ODOO["username"]
        password = settings.ODOO["password"]

        common = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/common")
        uid = common.authenticate(db, username, password, {})

        if not uid:
            return JsonResponse(
                {"status": "error", "message": "Odoo Authentication Failed"},
                status=500,
            )

        models = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/object")

        # ===== 6. Create partner in Odoo =====
        partner_id = models.execute_kw(
            db, uid, password,
            'res.partner', 'create',
            [{
                'name': name,
                'phone': partner_phone,
                'email': email_from,
                'is_job_seeker': True,
            }]
        )

        # ===== 7. Fetch group IDs =====
        portal_group = models.execute_kw(
            db, uid, password,
            'ir.model.data', 'xmlid_to_res_id',
            ['base.group_portal']
        )

        job_seeker_group = models.execute_kw(
            db, uid, password,
            'ir.model.data', 'xmlid_to_res_id',
            ['job_seekers.group_job_seeker']
        )

        # ===== 8. Create user account in Odoo =====
        user_vals = {
                'name': name,
                'login': partner_phone,
                'partner_id': partner_id,
                'groups_id': [(6, 0, [portal_group, job_seeker_group])],
                'password': str(name) + '@123',
            }
        if company_id:
            user_vals['company_id'] = int(company_id)
            user_vals['company_ids'] = [(4,int(company_id))]
        user_id = models.execute_kw(
            db, uid, password,
            'res.users', 'create',
            [user_vals]
        )

        # ===== 9. Link user back to partner =====
        models.execute_kw(
            db, uid, password,
            'res.partner', 'write',
            [[partner_id], {'user_id': user_id}]
        )

        # ===== 10. Get or create 'Applied' stage =====
        with connection.cursor() as cursor:
            cursor.execute(
                "SELECT id FROM hr_recruitment_stage WHERE LOWER(name) = 'applied' LIMIT 1"
            )
            stage_row = cursor.fetchone()

            if stage_row:
                stage_id = stage_row[0]
            else:
                cursor.execute(
                    """
                    INSERT INTO hr_recruitment_stage (name, create_date, write_date)
                    VALUES (%s, %s, %s)
                    RETURNING id
                    """,
                    ["Applied", dt.datetime.utcnow(), dt.datetime.utcnow()],
                )
                stage_id = cursor.fetchone()[0]

        # ===== 11. Build applicant values =====
        now = dt.datetime.now(dt.timezone.utc).replace(tzinfo=None)

        applicant_vals = {
            "name": name,
            "email_from": email_from,
            "partner_phone": partner_phone,
            "partner_id": partner_id,
            "stage_id": stage_id,
            "create_date": now,
            "write_date": now,
            "active": True,
            "create_uid": 1,
            "write_uid": 1,
        }

        # Optional fields
        if gender:
            applicant_vals["gender"] = gender
        if company_id:
            applicant_vals["company_id"] = company_id
        if date_of_birth:
            applicant_vals["date_of_birth"] = date_of_birth
        if type_id:
            try:
                applicant_vals["type_id"] = int(type_id)
            except ValueError:
                pass
        if qualification:
            applicant_vals["qualification"] = qualification
        if experience_level:
            applicant_vals["experience_level"] = experience_level
        if experience:
            applicant_vals["experience"] = experience
        if preferred_job_location_type:
            applicant_vals["preferred_job_location_type"] = preferred_job_location_type
        if address:
            applicant_vals["address"] = address
        if preferred_job_location:
            applicant_vals["preferred_job_location"] = preferred_job_location
        if available_to_join_weeks:
            applicant_vals["available_to_join_weeks"] = available_to_join_weeks
        if current_designation:
            applicant_vals["current_designation"] = current_designation
        if current_company:
            applicant_vals["current_company"] = current_company

        if current_monthly_gross_salary:
            applicant_vals["current_monthly_gross_salary"] = current_monthly_gross_salary

        # ===== 12. Insert into hr_applicant =====
        columns = ", ".join(applicant_vals.keys())
        placeholders = ", ".join(["%s"] * len(applicant_vals))
        values = list(applicant_vals.values())

        with connection.cursor() as cursor:
            cursor.execute(
                f"INSERT INTO hr_applicant ({columns}) VALUES ({placeholders}) RETURNING id",
                values,
            )
            applicant_id = cursor.fetchone()[0]

        bm_code = str(applicant_id)
        with connection.cursor() as cursor:
            cursor.execute(
                "UPDATE hr_applicant SET bm_code = %s WHERE id = %s",
                [bm_code, applicant_id]
            )
        # notify_odoo_cache_clear("hr.applicant", applicant_id)

        if applicant_image_file:
            encoded_image = base64.b64encode(applicant_image_file.read()).decode("utf-8")
            with connection.cursor() as cursor:
                cursor.execute(
                    """
                    UPDATE hr_applicant
                    SET applicant_image = %s
                    WHERE id = %s
                    """,
                    (encoded_image, applicant_id),
                )

        # ===== 13. Insert into applied_jobs =====
        applied_job_ids = []
        # Map salary details using role_id
        salary_by_role = {int(item["role_id"]): item for item in role_salaries}
        if job_role_ids_list:
            with connection.cursor() as cursor:
                for job_role_id in job_role_ids_list:
                    salary = salary_by_role.get(job_role_id, {})

                    salary_type = salary.get("salary_type")
                    expected_salary = salary.get("expected_salary")
                    cursor.execute(
                        """
                        INSERT INTO applied_jobs
                        (applicant_id, job_role_id, stage_id,salary_type,expected_salary,
                         create_uid, create_date, write_uid, write_date)
                        VALUES (%s, %s, %s, %s, %s, 1, %s, 1, %s)
                        RETURNING id
                        """,
                        [applicant_id, job_role_id, stage_id, salary_type if salary_type else None,
                        float(expected_salary) if expected_salary else None,now, now],
                    )
                    applied_job_ids.append(cursor.fetchone()[0])
        # ===== Store Applicant Languages =====

        language_ids = []

        for lang in language_proficiency:

            language_vals = {
                "applicant_id": applicant_id,
                "language": lang.get("language", ""),
                "can_read": bool(lang.get("read", False)),
                "can_write": bool(lang.get("write", False)),
                "can_speak": bool(lang.get("speak", False)),
            }

            if not language_vals["language"]:
                continue

            language_id = models.execute_kw(
                db, uid, password, "applicant.language","create", [language_vals])

            language_ids.append(language_id)

        print("Applicant Languages Created:", language_ids)

        # ===== 14. Store resume =====
        if resume_file:
            import tempfile
            original_filename = resume_file.name
            mimetype = resume_file.content_type or "application/octet-stream"
            file_ext = os.path.splitext(original_filename)[1].lower()

            # Save to temp file (needed for masking)
            tmp = tempfile.NamedTemporaryFile(delete=False, suffix=file_ext)
            tmp.write(resume_file.read())
            tmp.close()
            temp_path = tmp.name

            # Store ORIGINAL resume
            with open(temp_path, "rb") as f:
                encoded_file = base64.b64encode(f.read()).decode("utf-8")

            original_display_name = f"{name}_Original_Resume_{bm_code}"

            with connection.cursor() as cursor:
                cursor.execute(
                    """
                    INSERT INTO ir_attachment
                    (name, datas_fname, res_model, res_id, type, mimetype,
                     db_datas, create_date, write_date)
                    VALUES (%s, %s, %s, %s, 'binary', %s, %s, %s, %s)
                    """,
                    (
                        original_display_name,
                        original_filename,
                        "hr.applicant",
                        applicant_id,
                        mimetype,
                        encoded_file,
                        now,
                        now,
                    ),
                )

            # ===== Masking =====
            masked_path = None
            try:
                from resume_api.views import (
                    extract_text_from_pdf,
                    extract_text_using_ocr,
                    extract_text_from_docx,
                    normalize_text,
                    extract_name,
                    derive_name_from_filename,
                )
                invalid_names = {"unknown candidate", "about me", "resume", "cv", "profile", "summary"}
                original_name_without_ext = os.path.splitext(original_filename)[0]


                if file_ext == ".pdf":
                    # Extract name from PDF via OCR for accurate masking
                    pdf_text = extract_text_from_pdf(temp_path)
                    if not pdf_text:
                        pdf_text = extract_text_using_ocr(temp_path)
                    pdf_text = normalize_text(pdf_text or "")
                    ocr_name = extract_name(pdf_text) if pdf_text else None

                    # Fallback to filename or form name
                    invalid_names = {"unknown candidate", "about me", "resume", "cv", "profile", "summary"}
                    if not ocr_name or ocr_name.lower() in invalid_names:
                        ocr_name = derive_name_from_filename(original_filename) or name


                    masked_path = create_masked_pdf(
                        original_pdf_path=temp_path,
                        candidate_name=ocr_name,
                        bm_code=bm_code
                    )

                    masked_filename = f"{original_name_without_ext}_MASKED_{bm_code}.pdf"
                    masked_mimetype = "application/pdf"

                elif file_ext == ".docx":
                    # Extract name from DOCX via text extraction for accurate masking
                    docx_text = extract_text_from_docx(temp_path)
                    docx_text = normalize_text(docx_text or "")
                    ocr_name = extract_name(docx_text) if docx_text else None

                    # Fallback to filename or form name
                    invalid_names = {"unknown candidate", "about me", "resume", "cv", "profile", "summary"}
                    if not ocr_name or ocr_name.lower() in invalid_names:
                        ocr_name = derive_name_from_filename(original_filename) or name



                    masked_path = create_masked_docx(
                        original_docx_path=temp_path,
                        candidate_name=ocr_name,
                        bm_code=bm_code
                    )
                    masked_filename = f"{original_name_without_ext}_MASKED_{bm_code}.docx"
                    masked_mimetype = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

                if masked_path:
                    with open(masked_path, "rb") as f_masked:
                        encoded_masked = base64.b64encode(f_masked.read()).decode("utf-8")

                    masked_display_name = f"{name}_Masked_{bm_code}"

                    with connection.cursor() as cursor:
                        cursor.execute(
                            """
                            INSERT INTO ir_attachment
                            (name, datas_fname, res_model, res_id, type, mimetype,
                             db_datas, create_date, write_date)
                            VALUES (%s, %s, %s, %s, 'binary', %s, %s, %s, %s)
                            """,
                            (
                                masked_display_name,
                                masked_filename,
                                "hr.applicant",
                                applicant_id,
                                masked_mimetype,
                                encoded_masked,
                                now,
                                now,
                            ),
                        )

            except Exception as mask_err:
                import traceback
                print(f"Masking failed: {mask_err}")
                traceback.print_exc()

            finally:
                if masked_path and os.path.exists(masked_path):
                    os.unlink(masked_path)
                if temp_path and os.path.exists(temp_path):
                    os.unlink(temp_path)

        # ===== 15. Store signature =====
        if signature_filename:
            encoded_sig = base64.b64encode(signature_filename.read()).decode("utf-8")

            with connection.cursor() as cursor:
                cursor.execute(
                    """
                    UPDATE hr_applicant
                    SET signature_filename = %s, write_date = %s
                    WHERE id = %s
                    """,
                    (encoded_sig, now, applicant_id),
                )

            # notify_odoo_cache_clear("hr.applicant", applicant_id)

        return JsonResponse(
            {
                "status": "success",
                "phone_no": partner_phone,
                "password": str(name) + '@123',
                "message": "Application submitted successfully",
                "applicant_id": applicant_id,
                "bm_code": bm_code,
                "applied_job_ids": applied_job_ids,
            },
            status=200,
        )

    except Exception as e:
        print("submitJobSeekerDetailedApplicationAPI error:", e)
        return JsonResponse(
            {"status": "error", "message": str(e)},
            status=500,
        )

#===============JOB ROLE API================#

@api_view(['GET'])
def get_job_role(request):
    collar_type = request.GET.get('collar_type', None)

    query = """
        SELECT
            id AS role_id,
            name AS role_name,collar_type,description
        FROM hr_role
    """
    params = []

    if collar_type:
        query += " WHERE collar_type = %s"
        params.append(collar_type)

    query += " ORDER BY id ASC"

    with connection.cursor() as cursor:
        cursor.execute(query, params)
        columns = [column[0] for column in cursor.description]
        roles = [dict(zip(columns, row)) for row in cursor.fetchall()]

    return JsonResponse(roles, safe=False)

LANGUAGES = [
    "Tamil", "English", "Hindi", "Telugu", "Malayalam", "Kannada", "Bengali",
    "Marathi", "Gujarati", "Urdu", "Odia", "Punjabi", "Assamese", "Sanskrit",
]

@api_view(['GET'])
def get_languages(request):
    data = [
        {"language_id": index,"language_name": name}
        for index,name in enumerate(LANGUAGES, start=1)
    ]
    return JsonResponse(data, safe=False)

@api_view(['GET'])
def get_database_job_role(request):
    with connection.cursor() as cursor:
        query = """
            SELECT Distinct role AS role_name
            FROM hr_applicant
            ORDER BY role asc
        """
        cursor.execute(query)

        columns = [column[0] for column in cursor.description]

        roles = [
            dict(zip(columns, row))
            for row in cursor.fetchall()
        ]

        return JsonResponse(roles, safe=False)

@api_view(["POST"])
def reset_user_password(request):

    if request.method != "POST":
        return JsonResponse(
            {"status": "error", "message": "Only POST allowed"},
            status=405
        )

    try:
        try:
            data = request.data if hasattr(request, "data") else json.loads(request.body.decode("utf-8"))
        except Exception:
            data = json.loads(request.body.decode("utf-8"))

        login = str(data.get("login", "")).strip()
        old_password = data.get("old_password")
        new_password = data.get("new_password")

        missing = [fld for fld in ("login", "old_password", "new_password") if not data.get(fld)]
        if missing:
            return JsonResponse(
                {"status": "error", "message": f"Missing required fields: {', '.join(missing)}"},
                status=400
            )

        odoo_conf = getattr(settings, "ODOO", None)
        if not odoo_conf:
            return JsonResponse(
                {"status": "error", "message": "Odoo configuration not found"},
                status=500
            )

        url = odoo_conf.get("url")
        db = odoo_conf.get("db")
        master_user = odoo_conf.get("username")
        master_pwd = odoo_conf.get("password")

        common = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/common")
        uid = common.authenticate(db, master_user, master_pwd, {})

        if not uid:
            return JsonResponse(
                {"status": "error", "message": "Master authentication failed"},
                status=401
            )

        models = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/object")

        user_ids = models.execute_kw(
            db, uid, master_pwd,
            'res.users', 'search',
            [[('login', '=', login)]]
        )

        if not user_ids:
            return JsonResponse(
                {"status": "error", "message": "User not found"},
                status=404
            )

        verify_user = common.authenticate(db, login, old_password, {})

        if not verify_user:
            return JsonResponse(
                {"status": "error", "message": "Old password is incorrect"},
                status=401
            )

        try:
            models.execute_kw(
                db, uid, master_pwd,
                'res.users', 'write',
                [[user_ids[0]], {'password': new_password}]
            )
        except Exception as e:
            return JsonResponse(
                {"status": "error", "message": f"Password update failed: {str(e)}"},
                status=500
            )

        return JsonResponse(
            {"status": "success", "message": "Password updated successfully"}
            #status=200
        )

    except Exception as e:
        return JsonResponse(
            {"status": "error", "message": str(e)},
            status=500
        )






def check_password_reset_exist():
    """
    Creates password_reset_token table if it does not exist (PostgreSQL).
    """
    create_table_sql = """
    CREATE TABLE IF NOT EXISTS password_reset_token (
        id SERIAL PRIMARY KEY,
        user_id INTEGER NOT NULL,
        token VARCHAR(255) NOT NULL UNIQUE,
        created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
        expires_at TIMESTAMP NOT NULL,
        is_used BOOLEAN NOT NULL DEFAULT FALSE
    );

    CREATE INDEX IF NOT EXISTS idx_password_reset_user_id
    ON password_reset_token (user_id);

    CREATE INDEX IF NOT EXISTS idx_password_reset_token
    ON password_reset_token (token);
    """
    with connection.cursor() as cursor:
        cursor.execute(create_table_sql)


from datetime import timedelta
import secrets
from rest_framework.permissions import AllowAny
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

@api_view(["POST"])
@permission_classes([AllowAny])
def send_reset_password_link(request):
    check_password_reset_exist()

    phone_number = request.data.get("phone_number")

    if not phone_number:
        return Response(
            {"message": "Phone number is required"},
            status=400
        )

    with connection.cursor() as cursor:

        # Step 1: Find user in res_users using phone number (login field)
        cursor.execute(
            """
            SELECT id
            FROM res_users
            WHERE login = %s AND active = TRUE
            """,
            [phone_number]
        )
        row = cursor.fetchone()

        if not row:
            return Response(
                {"message": "No account found with this phone number"},
                status=404
            )

        user_id = row[0]

        # Step 2: Get email and name from res_partner using partner_id (= user_id in res_partner)
        cursor.execute(
            """
            SELECT email, name
            FROM res_partner
            WHERE user_id = %s
            """,
            [user_id]
        )
        partner_row = cursor.fetchone()

        if not partner_row or not partner_row[0]:
            return Response(
                {"message": "No email associated with this account"},
                status=404
            )

        email = partner_row[0]
        user_name = partner_row[1]

        # Step 3: Generate token and store in password_reset_token
        token = secrets.token_urlsafe(150)
        created_at = timezone.now()
        expires_at = created_at + timedelta(hours=24)  # valid for 24 hours

        cursor.execute(
            """
            INSERT INTO password_reset_token (user_id, token, created_at, expires_at)
            VALUES (%s, %s, %s, %s)
            """,
            [user_id, token, created_at, expires_at]
        )


    reset_link = f"{settings.REACT_IP}/reset_password_link?token={token}"

    try:
        msg = MIMEMultipart()
        msg["From"] = settings.EMAIL_HOST_USER
        msg["To"] = email
        msg["Subject"] = "Reset Your Password"

        body = f"""
Hello {user_name},

Click the link below to reset your password.

{reset_link}

This link is valid for 24 hours. If you didn't request this, please ignore this email.

Best regards,
BlueMazdoor Team
        """
        msg.attach(MIMEText(body, "plain"))

        server = smtplib.SMTP_SSL(settings.EMAIL_HOST, settings.EMAIL_PORT)
        server.login(settings.EMAIL_HOST_USER, settings.EMAIL_HOST_PASSWORD)
        server.sendmail(settings.EMAIL_HOST_USER, email, msg.as_string())
        server.quit()

    except Exception:
        pass

    # return Response(
    #     {"message": "Password reset link sent successfully",
    #      "link_sent_to_email": "email"},
    #     status=200
    # )
    return Response(
        {"message": "Password reset link sent successfully", "sent_to": email}
        #status=200
    )

@csrf_exempt
@api_view(["POST"])
@permission_classes([AllowAny])
def reset_password(request):
    token = request.data.get("token")
    new_password = request.data.get("password")

    if not token or not new_password:
        return Response(
            {"error": "Token and password required"},
            status=400
        )

    with connection.cursor() as cursor:
        cursor.execute("""
            SELECT id, user_id,created_at, is_used
            FROM password_reset_token
            WHERE token = %s
        """, [token])
        record = cursor.fetchone()

        if not record:
            return Response({"error": "Invalid token"}, status=422)

        token_id, user_id,created_at,is_used = record

        if is_used:
            return Response({"error": "Token already used"}, status=409)

        if timezone.is_naive(created_at):
            created_at = timezone.make_aware(created_at)

        if timezone.now() > created_at + timedelta(hours=24):
            return Response({"error": "Token expired"}, status=401)

        cursor.execute("""
            SELECT login
            FROM res_users
            WHERE id = %s
        """, [user_id])
        user_row = cursor.fetchone()

        if not user_row:
            return Response({"error": "User not found"}, status=404)

        login = user_row[0]

    odoo = settings.ODOO

    common = xmlrpc.client.ServerProxy(f"{odoo['url']}/xmlrpc/2/common")
    uid = common.authenticate(
        odoo["db"],
        odoo["username"],
        odoo["password"],
        {}
    )

    if not uid:
        return Response({"error": "Odoo authentication failed"}, status=500)

    models = xmlrpc.client.ServerProxy(f"{odoo['url']}/xmlrpc/2/object")

    user_ids = models.execute_kw(
        odoo["db"], uid, odoo["password"],
        "res.users", "search",
        [[("login", "=", login)]],
        {"limit": 1}
    )

    if not user_ids:
        return Response({"error": "User not found in Odoo"}, status=404)

    models.execute_kw(
        odoo["db"], uid, odoo["password"],
        "res.users", "write",
        [[user_ids[0]], {"password": new_password}]
    )

    with connection.cursor() as cursor:
        cursor.execute("""
            UPDATE password_reset_token
            SET is_used = TRUE
            WHERE id = %s
        """, [token_id])

    return Response(
        {"message": "Password reset successful"}
        #status=200
    )

ERROR_MSG = "This password reset link is invalid or has expired."


@csrf_exempt
@api_view(["POST"])
@permission_classes([AllowAny])
def verify_reset_token(request):
    token = request.data.get("token")

    if not token:
        return Response({"error": ERROR_MSG}, status=404)

    with connection.cursor() as cursor:
        cursor.execute("""
            SELECT created_at, is_used
            FROM password_reset_token
            WHERE token = %s
        """, [token])
        record = cursor.fetchone()

        if not record:
            return Response({"error": ERROR_MSG}, status=404)

        created_at, is_used = record

        if is_used:
            return Response({"error": ERROR_MSG}, status=409)

        if timezone.is_naive(created_at):
            created_at = timezone.make_aware(created_at)

        if timezone.now() > created_at + timedelta(hours=24):
            return Response({"error": ERROR_MSG}, status=400)

    return Response({"message": "Token is valid"}) #status=200)


@api_view(["GET"])
def get_all_constituency(request):
    with connection.cursor() as cursor:
        query = """SELECT A.id as constituency_id,A.constituency_name FROM hrms_constituency A """
        cursor.execute(query)
        columns = [column[0] for column in cursor.description]
        mycheck = [dict(zip(columns, row)) for row in cursor.fetchall()]
        return JsonResponse(mycheck, safe=False)


@api_view(["GET"])
def get_area_by_constituency(request):
    constituency_id = request.GET.get('constituency_id')
    with connection.cursor() as cursor:
        query = """SELECT A.id as area_id,A.area,A.city FROM hrms_area A where A.constituency_id=%s"""
        cursor.execute(query,[constituency_id])
        columns = [column[0] for column in cursor.description]
        mycheck = [dict(zip(columns, row)) for row in cursor.fetchall()]
        return JsonResponse(mycheck, safe=False)


@api_view(['POST'])
def register_franchisee_user(request):
    try:
        name = request.data.get("name")
        email = request.data.get("email", '')
        phone_no = request.data.get("phone_no")
        company_name = request.data.get("company_name")
        address = request.data.get("address",'')

        if not name or not phone_no or not company_name:
            return JsonResponse({"status": "failure", "message": "Name, phone_no,company_name are required"},
                                status=400)

        # authenticate
        common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")
        uid = common.authenticate(odoo_db, odoo_username, odoo_password, {})
        if not uid:
            return JsonResponse({"status": "error", "message": "Odoo Authentication Failed"}, status=500)

        models = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/object")

        # ===== 1. Check user exist =====
        existing = models.execute_kw(odoo_db, uid, odoo_password, 'res.users', 'search',
                                     [[('login', '=', phone_no.lower())]], {'limit': 1})
        if existing:
            return JsonResponse({"status": "error", "message": "User already exists"}, status=409)

        company_vals = {"name": company_name, "email": email, "phone": phone_no, }
        company_id = None
        password = str(name) + '@123'
        company_name_clean = company_name.strip()

        try:
            c_existing = models.execute_kw(odoo_db, uid, odoo_password, 'res.company', 'search',
                                           [[('name', 'ilike', company_name_clean)]], {'limit': 1})
            company_id = c_existing[0] if c_existing else models.execute_kw(odoo_db, uid, odoo_password, 'res.company',
                                                                            'create', [company_vals])
            user_vals = {
                "name": name,
                "login": phone_no,
                "phone": phone_no,
                "email": email if email else False,
                "street":  address,
                "password": password,
                "company_id": company_id,  # HARD CODED
                "company_ids": [(4, company_id)]
            }
            user_id = models.execute_kw(odoo_db, uid, odoo_password, 'res.users', 'create', [user_vals])

            try:
                recruitment_franchisee = get_group('hrms_franchisee.group_job_franchisee', models, uid)
                recruitment_officer = get_group('hr_recruitment.group_hr_recruitment_user', models, uid)
                recruitment_manager = get_group('hr_recruitment.group_hr_recruitment_manager', models, uid)

                # add Recruitment framchisee
                if recruitment_franchisee:
                    models.execute_kw(
                        odoo_db, uid, odoo_password,
                        'res.groups', 'write',
                        [[recruitment_franchisee], {'users': [(4, user_id)]}]
                    )
                # REMOVE Recruitment Officer
                if recruitment_officer:
                    models.execute_kw(
                        odoo_db, uid, odoo_password,
                        'res.groups', 'write',
                        [[recruitment_officer], {'users': [(3, user_id)]}]
                    )

                # REMOVE Recruitment Manager
                if recruitment_manager:
                    models.execute_kw(
                        odoo_db, uid, odoo_password,
                        'res.groups', 'write',
                        [[recruitment_manager], {'users': [(3, user_id)]}]
                    )

                print("User added to group successfully")

                user_data = models.execute_kw(
                    odoo_db, uid, odoo_password,
                    'res.users', 'search_read',
                    [[('id', '=', user_id)]],
                    {'fields': ['partner_id'], 'limit': 1}
                )

                partner_id = user_data[0]['partner_id'][0]
                print(partner_id)

                franch_vals = {
                    "partner_id": partner_id, 'user_id': user_id, "company_id": company_id,'address':address
                }
                franch_id = models.execute_kw(odoo_db, uid, odoo_password, 'hrms.franchisee', 'create',
                                               [franch_vals])
            except Exception as e:
                print(e)
                pass
        except Exception as e:
            return JsonResponse({
                "status": "error",
                "message": f"Failed to create user: {str(e)}"
            }, status=500)

        return JsonResponse({
            "status": "success",
            "message": "Employer created successfully!",
            "user_id": user_id, 'password': password, 'phone_no': phone_no
        })  # status=200)


    except Exception as e:
        print("create_employer error:", e)
        return JsonResponse({"status": "failure", "message": str(e)}, status=500)


@api_view(["GET"])
def get_job_video(request):
    try:
        print(request.GET)
        attachment_id = request.GET.get('attachment_id')
        if not attachment_id:
            return JsonResponse({'error': 'Attachment ID is required'})

        try:
            attachment_id = int(attachment_id)
        except ValueError:
            return JsonResponse({'error': 'Invalid attachment ID'})
        print(attachment_id)
        # authenticate
        common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")
        uid = common.authenticate(odoo_db, odoo_username, odoo_password, {})
        if not uid:
            return JsonResponse({"status": "error", "message": "Odoo Authentication Failed"}, status=500)

        models = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/object")
        # 📦 Fetch job record (adjust field name if needed)
        job_data = models.execute_kw(
            odoo_db,
            uid,
            odoo_password,
            "ir.attachment",
            "read",
            [[attachment_id]],
            {"fields": ["id", 'datas_fname', 'datas', 'mimetype']}
        )

        if not job_data:
            return JsonResponse({"error": "Job not found"})

        job = job_data[0]

        video_data = job.get("datas")  # binary field
        if not video_data:
            return JsonResponse({"error": "No video found for this job"})

        filename = job.get("datas_fname") or "video.mp4"

        mimetype = job.get("mimetype")
        if not mimetype and filename:
            mimetype, _ = mimetypes.guess_type(filename)
        if not mimetype:
            mimetype = "video/mp4"
        print(mimetype)

        # 🎥 Return video
        response = HttpResponse(
            base64.b64decode(video_data),
            content_type=mimetype
        )
        response["Content-Disposition"] = f'inline; filename="{filename}"'

        return response
    except Exception as e:
        print(e)
        return JsonResponse({'error': str(e)}, status=500)



def process_video_transcription(applicant_id):
    import base64, tempfile, os, io, datetime

    from groq import Groq
    from django.db import connection
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.lib import colors
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, HRFlowable
    from reportlab.lib.enums import TA_LEFT, TA_CENTER

    tmp_path = None
    try:
        with connection.cursor() as cursor:
            cursor.execute("""
                SELECT id, name, datas_fname, db_datas
                FROM ir_attachment
                WHERE res_id = %s
                AND res_model = 'hr.applicant'
                AND (
                    mimetype ILIKE '%%video%%'
                    OR datas_fname ILIKE '%%.mp4'
                    OR datas_fname ILIKE '%%.webm'
                    OR datas_fname ILIKE '%%.mov'
                )
                ORDER BY create_date DESC
                LIMIT 1
            """, [applicant_id])
            attachment = cursor.fetchone()
            if not attachment:
                print(f"⚠️ No video found for applicant_id={applicant_id}")
                return
            _, attachment_name, datas_fname, db_datas = attachment
            video_bytes = base64.b64decode(db_datas)
            ext = os.path.splitext(datas_fname)[1].lower() or '.mp4'

        with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
            tmp.write(video_bytes)
            tmp_path = tmp.name

        client = Groq(api_key=settings.GROQ_API_KEY)
        with open(tmp_path, "rb") as audio_file:
            response = client.audio.translations.create(
                model="whisper-large-v3",
                file=audio_file,
                response_format="text"
            )
        extracted_text = response.strip()

        pdf_number = get_next_pdf_number()
        pdf_filename = f"Extracted_job_description_{pdf_number}.pdf"
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=A4,
                                rightMargin=2.5*cm, leftMargin=2.5*cm,
                                topMargin=2.5*cm, bottomMargin=2.5*cm)
        styles = getSampleStyleSheet()
        title_style = ParagraphStyle("T", parent=styles["Title"], fontSize=22,
                                     textColor=colors.HexColor("#1a1a2e"),
                                     alignment=TA_CENTER, fontName="Helvetica-Bold", spaceAfter=6)
        subtitle_style = ParagraphStyle("S", parent=styles["Normal"], fontSize=10,
                                        textColor=colors.HexColor("#666666"),
                                        alignment=TA_CENTER, fontName="Helvetica", spaceAfter=4)
        label_style = ParagraphStyle("L", parent=styles["Normal"], fontSize=9,
                                     textColor=colors.HexColor("#888888"),
                                     fontName="Helvetica-Bold", spaceBefore=14, spaceAfter=4)
        body_style = ParagraphStyle("B", parent=styles["Normal"], fontSize=11,
                                    textColor=colors.HexColor("#2d2d2d"),
                                    fontName="Helvetica", leading=18, spaceAfter=10, alignment=TA_LEFT)
        footer_style = ParagraphStyle("F", parent=styles["Normal"], fontSize=8,
                                      textColor=colors.HexColor("#aaaaaa"),
                                      fontName="Helvetica", alignment=TA_CENTER)
        story = []
        story.append(Spacer(1, 0.3*cm))
        story.append(Paragraph("Job Description", title_style))
        story.append(Paragraph("Auto-extracted via Groq Whisper AI", subtitle_style))
        story.append(Spacer(1, 0.2*cm))
        story.append(HRFlowable(width="100%", thickness=2, color=colors.HexColor("#1a1a2e"), spaceAfter=10))
        now = datetime.datetime.now().strftime("%d %B %Y, %I:%M %p")
        story.append(Paragraph("GENERATED ON", label_style))
        story.append(Paragraph(now, body_style))
        story.append(Paragraph("LANGUAGE OUTPUT", label_style))
        story.append(Paragraph("English (auto-translated by Groq Whisper AI)", body_style))
        story.append(Spacer(1, 0.3*cm))
        story.append(HRFlowable(width="100%", thickness=0.5, color=colors.HexColor("#cccccc"), spaceAfter=14))
        story.append(Paragraph("JOB DESCRIPTION", label_style))
        story.append(Spacer(1, 0.2*cm))
        for para in extracted_text.split("\n"):
            para = para.strip()
            if para:
                story.append(Paragraph(para, body_style))
        story.append(Spacer(1, 0.5*cm))
        story.append(HRFlowable(width="100%", thickness=0.5, color=colors.HexColor("#cccccc"), spaceAfter=8))
        story.append(Paragraph("Auto-generated by Groq Whisper AI. Please review before publishing.", footer_style))
        doc.build(story)
        pdf_bytes = buffer.getvalue()
        pdf_base64 = base64.b64encode(pdf_bytes).decode('utf-8')

        with connection.cursor() as cursor:
            cursor.execute("""
                INSERT INTO ir_attachment 
                    (name, datas_fname, res_model, res_id, type, mimetype, db_datas, create_date, write_date)
                VALUES (%s, %s, %s, %s, %s, %s, %s, NOW(), NOW())
                RETURNING id
            """, [pdf_filename, pdf_filename, 'hr.applicant',
                  applicant_id, 'binary', 'application/pdf', pdf_base64])

            cursor.execute("""
                UPDATE hr_applicant
                SET voice_note_content = %s,
                    voice_note_pdf = %s,
                    voice_note_pdf_filename = %s
                WHERE id = %s
            """, [extracted_text, pdf_base64, pdf_filename, applicant_id])
        # ✅ Generate professional resume PDF from extracted text
        generate_resume_pdf_from_text(extracted_text, applicant_id, pdf_number)
        print(f"✅ Transcription done for applicant_id={applicant_id}")

    except Exception as e:
        print(f"❌ Transcription failed for applicant_id={applicant_id}: {str(e)}")
    finally:
        if tmp_path and os.path.exists(tmp_path):
            os.remove(tmp_path)

#---------------------------------------------------------------------------------#
#-------------------Resume generation function for bm_code-------------------------#
#---------------------------------------------------------------------------------#

def generate_resume_pdf_from_text(extracted_text, applicant_id, pdf_number):
    import io, datetime, base64
    from groq import Groq
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.lib import colors
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, HRFlowable, Table, TableStyle
    from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT

    try:
        print("=" * 55)
        print(f"🚀 RESUME GENERATION STARTED for applicant_id={applicant_id}")
        print("=" * 55)

        # ── Step 1: Use Claude to convert extracted text into structured resume JSON ──
        print("\n🤖 Step 1: Sending extracted text to GROK LLAMA MODEL AI...")
        print(f"📝 Extracted text length: {len(extracted_text)} characters")
        client = Groq(api_key=settings.GROQ_API_KEY)
        prompt = f"""
You are a professional resume writer. Convert the following extracted job description or spoken text into a clean, structured professional resume/CV in JSON format.

Extracted Text:
\"\"\"{extracted_text}\"\"\"

Return ONLY a valid JSON object with this exact structure (no extra text, no markdown):
{{
  "name": "Candidate Name or Unknown",
  "contact": {{
    "phone": "",
    "email": "",
    "location": ""
  }},
  "summary": "2-3 sentence professional summary based on the text",
  "experience": [
    {{
      "title": "Job Title",
      "company": "Company Name",
      "duration": "Duration",
      "responsibilities": ["responsibility 1", "responsibility 2"]
    }}
  ],
  "skills": ["skill1", "skill2", "skill3"],
  "education": [
    {{
      "degree": "Degree Name",
      "institution": "Institution",
      "year": "Year"
    }}
  ],
  "languages": ["English"]
}}

If any field is not mentioned in the text, use empty string or empty list. Do NOT invent false information. Only use what is present or can be reasonably inferred from the text.
"""
        response = client.chat.completions.create(
            model="openai/gpt-oss-120b",
            messages=[{"role": "user", "content": prompt}],
            max_tokens=1000
        )

        import json

        raw = response.choices[0].message.content.strip()
        # Strip markdown code fences if present
        if raw.startswith("```"):
            raw = raw.split("```")[1]
            if raw.startswith("json"):
                raw = raw[4:]

        resume_data = json.loads(raw.strip())
        print("✅ GROK AI responded successfully!")
        print(f"👤 Name extracted      : {resume_data.get('name', 'N/A')}")
        print(f"🛠  Skills found        : {resume_data.get('skills', [])}")
        print(f"💼 Experience entries  : {len(resume_data.get('experience', []))}")
        print(f"🎓 Education entries   : {len(resume_data.get('education', []))}")
        print(f"🌐 Languages           : {resume_data.get('languages', [])}")

        # ── Step 2: Generate beautified Resume PDF ──
        print(f"\n📄 Step 2: Generating professional Resume PDF...")
        print(f"📁 PDF filename        : Extracted_job_description_to_professional_Resume_{pdf_number}.pdf")
        # ── Step 2: Generate beautified Resume PDF ──
        pdf_filename = f"Extracted_job_description_to_professional_Resume_{pdf_number}.pdf"
        pdf_filename = f"Extracted_job_description_to_professional_Resume_{pdf_number}.pdf"
        buffer = io.BytesIO()

        doc = SimpleDocTemplate(buffer, pagesize=A4,
                                rightMargin=2*cm, leftMargin=2*cm,
                                topMargin=2*cm, bottomMargin=2*cm)

        PRIMARY   = colors.HexColor("#1a1a2e")
        SECONDARY = colors.HexColor("#16213e")
        ACCENT    = colors.HexColor("#0f3460")
        LIGHT     = colors.HexColor("#f5f5f5")
        GRAY      = colors.HexColor("#666666")
        WHITE     = colors.white

        name_style = ParagraphStyle("Name", fontSize=26, textColor=WHITE,
                                    fontName="Helvetica-Bold", alignment=TA_CENTER, spaceAfter=4)
        contact_style = ParagraphStyle("Contact", fontSize=9, textColor=colors.HexColor("#cccccc"),
                                       fontName="Helvetica", alignment=TA_CENTER, spaceAfter=2)
        section_style = ParagraphStyle("Section", fontSize=11, textColor=PRIMARY,
                                       fontName="Helvetica-Bold", spaceBefore=14, spaceAfter=4)
        body_style = ParagraphStyle("Body", fontSize=10, textColor=colors.HexColor("#2d2d2d"),
                                    fontName="Helvetica", leading=16, spaceAfter=4)
        bullet_style = ParagraphStyle("Bullet", fontSize=10, textColor=colors.HexColor("#2d2d2d"),
                                      fontName="Helvetica", leading=15, leftIndent=12, spaceAfter=2)
        job_title_style = ParagraphStyle("JobTitle", fontSize=10, textColor=ACCENT,
                                         fontName="Helvetica-Bold", spaceAfter=1)
        sub_style = ParagraphStyle("Sub", fontSize=9, textColor=GRAY,
                                   fontName="Helvetica", spaceAfter=4)

        story = []

        # ── Header banner ──
        name = resume_data.get("name", "Candidate")
        contact = resume_data.get("contact", {})
        contact_parts = [v for v in [contact.get("phone"), contact.get("email"), contact.get("location")] if v]
        contact_line = "  |  ".join(contact_parts) if contact_parts else "Contact details not provided"

        header_data = [[Paragraph(name, name_style)],
                       [Paragraph(contact_line, contact_style)]]
        header_table = Table(header_data, colWidths=[17*cm])
        header_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, -1), PRIMARY),
            ('ALIGN',      (0, 0), (-1, -1), 'CENTER'),
            ('TOPPADDING',    (0, 0), (-1, -1), 18),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 18),
            ('LEFTPADDING',   (0, 0), (-1, -1), 10),
            ('RIGHTPADDING',  (0, 0), (-1, -1), 10),
            ('ROUNDEDCORNERS', [6]),
        ]))
        story.append(header_table)
        story.append(Spacer(1, 0.4*cm))

        # ── Summary ──
        summary = resume_data.get("summary", "")
        if summary:
            story.append(Paragraph("PROFESSIONAL SUMMARY", section_style))
            story.append(HRFlowable(width="100%", thickness=1.5, color=PRIMARY, spaceAfter=6))
            story.append(Paragraph(summary, body_style))
            story.append(Spacer(1, 0.2*cm))

        # ── Skills ──
        skills = resume_data.get("skills", [])
        if skills:
            story.append(Paragraph("SKILLS", section_style))
            story.append(HRFlowable(width="100%", thickness=1.5, color=PRIMARY, spaceAfter=6))
            skills_text = "  •  ".join(skills)
            skill_box_data = [[Paragraph(skills_text, ParagraphStyle("SK", fontSize=10,
                                fontName="Helvetica", textColor=SECONDARY, leading=16))]]
            skill_table = Table(skill_box_data, colWidths=[17*cm])
            skill_table.setStyle(TableStyle([
                ('BACKGROUND',    (0, 0), (-1, -1), LIGHT),
                ('TOPPADDING',    (0, 0), (-1, -1), 8),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
                ('LEFTPADDING',   (0, 0), (-1, -1), 10),
                ('RIGHTPADDING',  (0, 0), (-1, -1), 10),
            ]))
            story.append(skill_table)
            story.append(Spacer(1, 0.2*cm))

        # ── Experience ──
        experience = resume_data.get("experience", [])
        if experience:
            story.append(Paragraph("WORK EXPERIENCE", section_style))
            story.append(HRFlowable(width="100%", thickness=1.5, color=PRIMARY, spaceAfter=6))
            for exp in experience:
                story.append(Paragraph(exp.get("title", ""), job_title_style))
                company_duration = f"{exp.get('company', '')}  |  {exp.get('duration', '')}"
                story.append(Paragraph(company_duration, sub_style))
                for resp in exp.get("responsibilities", []):
                    story.append(Paragraph(f"• {resp}", bullet_style))
                story.append(Spacer(1, 0.2*cm))

        # ── Education ──
        education = resume_data.get("education", [])
        if education:
            story.append(Paragraph("EDUCATION", section_style))
            story.append(HRFlowable(width="100%", thickness=1.5, color=PRIMARY, spaceAfter=6))
            for edu in education:
                story.append(Paragraph(edu.get("degree", ""), job_title_style))
                inst_year = f"{edu.get('institution', '')}  |  {edu.get('year', '')}"
                story.append(Paragraph(inst_year, sub_style))

        # ── Languages ──
        languages = resume_data.get("languages", [])
        if languages:
            story.append(Spacer(1, 0.2*cm))
            story.append(Paragraph("LANGUAGES", section_style))
            story.append(HRFlowable(width="100%", thickness=1.5, color=PRIMARY, spaceAfter=6))
            story.append(Paragraph("  •  ".join(languages), body_style))

        # ── Footer ──
        story.append(Spacer(1, 0.5*cm))
        story.append(HRFlowable(width="100%", thickness=0.5, color=colors.HexColor("#cccccc"), spaceAfter=6))
        story.append(Paragraph(
            f"Auto-generated professional resume by GROK AI  |  {datetime.datetime.now().strftime('%d %B %Y')}",
            ParagraphStyle("Footer", fontSize=8, textColor=colors.HexColor("#aaaaaa"),
                           fontName="Helvetica", alignment=TA_CENTER)
        ))

        doc.build(story)
        pdf_bytes = buffer.getvalue()
        pdf_base64 = base64.b64encode(pdf_bytes).decode('utf-8')
        print(f"✅ Resume PDF generated successfully!")
        print(f"📦 PDF size            : {round(len(pdf_bytes) / 1024, 2)} KB")

        # ── Step 3: Store in ir_attachment ──
        print(f"\n💾 Step 3: Storing Resume PDF in ir_attachment...")


        from django.db import connection
        with connection.cursor() as cursor:
            cursor.execute("""
                INSERT INTO ir_attachment
                    (name, datas_fname, res_model, res_id, type, mimetype, db_datas, create_date, write_date)
                VALUES (%s, %s, %s, %s, %s, %s, %s, NOW(), NOW())
                RETURNING id
            """, [pdf_filename, pdf_filename, 'hr.applicant',
                  applicant_id, 'binary', 'application/pdf', pdf_base64])
            attachment_id = cursor.fetchone()[0]


        print(f"✅ Resume PDF stored successfully!")
        print(f"📎 Filename            : {pdf_filename}")
        print(f"🔑 Attachment ID       : {attachment_id}")
        print(f"🔗 Linked to applicant : {applicant_id}")
        print("=" * 55)
        print("🎉 RESUME GENERATION COMPLETE")
        print("=" * 55)



    except Exception as e:
        print("=" * 55)
        print(f"❌ RESUME GENERATION FAILED")
        print(f"👤 applicant_id        : {applicant_id}")
        print(f"💥 Error               : {str(e)}")
        import traceback
        traceback.print_exc()
        print("=" * 55)

#---------------------------------------------------------------------------------#
#-------------------Resume generation function for job_id-------------------------#
#---------------------------------------------------------------------------------#
def generate_job_pdf_from_text(job_id, pdf_number):
    import io, datetime, base64, json
    from groq import Groq
    from django.db import connection
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.lib import colors
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, HRFlowable, Table, TableStyle
    from reportlab.lib.enums import TA_LEFT, TA_CENTER

    try:
        print("=" * 55)
        print(f"🚀 JOB PDF GENERATION STARTED for job_id={job_id}")
        print("=" * 55)

        # ── Step 1: Fetch extracted text ──
        print(f"\n🔍 Step 1: Fetching extracted text for job_id={job_id}...")
        extracted_text = None

        with connection.cursor() as cursor:

            # First try transcribed_voice_note_content from hr_job
            cursor.execute(
                "SELECT transcribed_voice_note_content FROM hr_job WHERE id = %s LIMIT 1;",
                [job_id]
            )
            row = cursor.fetchone()
            if row and row[0]:
                extracted_text = row[0]
                print(f"✅ Text fetched from hr_job.transcribed_voice_note_content. Length: {len(extracted_text)} chars")
            else:
                print(f"⚠️  transcribed_voice_note_content is empty. Falling back to ir_attachment PDF...")

                # Fallback — fetch Extracted_job_description PDF from ir_attachment
                cursor.execute("""
                    SELECT datas_fname, db_datas
                    FROM ir_attachment
                    WHERE res_model = 'hr.job'
                    AND res_id = %s
                    AND datas_fname ILIKE %s
                    ORDER BY create_date DESC
                    LIMIT 1;
                """, [job_id, "%Extracted_job_description%"])

                jd_attachment = cursor.fetchone()

                if not jd_attachment:
                    print(f"❌ No Extracted_job_description PDF found for job_id={job_id}. Aborting.")
                    return

                jd_fname, jd_db_datas = jd_attachment
                if isinstance(jd_db_datas, memoryview):
                    jd_db_datas = bytes(jd_db_datas)

                import tempfile, os, uuid
                jd_pdf_bytes = base64.b64decode(jd_db_datas)
                jd_temp_path = os.path.join(tempfile.gettempdir(), f"jd_job_pdf_{uuid.uuid4().hex}.pdf")
                with open(jd_temp_path, 'wb') as jdf:
                    jdf.write(jd_pdf_bytes)

                try:
                    from resume_api.views import extract_text_from_pdf, extract_text_using_ocr
                    raw_text = extract_text_from_pdf(jd_temp_path)
                    if not raw_text:
                        raw_text = extract_text_using_ocr(jd_temp_path)
                finally:
                    if os.path.exists(jd_temp_path):
                        os.unlink(jd_temp_path)

                # Extract content under JOB DESCRIPTION heading
                if raw_text:
                    normalized = raw_text.replace('\n', ' ').strip()
                    jd_marker = "JOB DESCRIPTION"
                    jd_index = normalized.upper().find(jd_marker)
                    extracted_text = normalized[jd_index + len(jd_marker):].strip() if jd_index != -1 else normalized

                print(f"✅ Text extracted from PDF. Length: {len(extracted_text) if extracted_text else 0} chars")

        if not extracted_text:
            print(f"❌ No text available to generate PDF for job_id={job_id}. Aborting.")
            return

        # ── Step 2: Send to Groq LLaMA ──
        print(f"\n🤖 Step 2: Sending text to Groq LLaMA model...")
        print(f"📝 Text length: {len(extracted_text)} characters")

        client = Groq(api_key=settings.GROQ_API_KEY)
        prompt = f"""
You are a professional job description writer. Convert the following extracted spoken text into a clean, structured Job Description in JSON format.

Extracted Text:
\"\"\"{extracted_text}\"\"\"

Return ONLY a valid JSON object with this exact structure (no extra text, no markdown):
{{
  "job_title": "Job Title or Unknown",
  "company": "Company Name or Unknown",
  "contact": {{
    "phone": "",
    "email": "",
    "location": ""
  }},
  "summary": "2-3 sentence summary of the job",
  "requirements": [
    "requirement 1",
    "requirement 2"
  ],
  "skills": ["skill1", "skill2", "skill3"],
  "qualifications": [
    "qualification 1"
  ],
  "salary": "",
  "experience_required": "",
  "working_hours": "",
  "languages": ["English"]
}}

If any field is not mentioned in the text, use empty string or empty list. Do NOT invent false information. Only use what is present or can be reasonably inferred from the text.
"""
        response = client.chat.completions.create(
            model="openai/gpt-oss-120b",
            messages=[{"role": "user", "content": prompt}],
            max_tokens=1000
        )

        raw = response.choices[0].message.content.strip()
        if raw.startswith("```"):
            raw = raw.split("```")[1]
            if raw.startswith("json"):
                raw = raw[4:]

        job_data = json.loads(raw.strip())
        print(f"✅ Groq LLaMA responded successfully!")
        print(f"💼 Job Title           : {job_data.get('job_title', 'N/A')}")
        print(f"🏢 Company             : {job_data.get('company', 'N/A')}")
        print(f"🛠  Skills              : {job_data.get('skills', [])}")
        print(f"📋 Requirements        : {len(job_data.get('requirements', []))}")

        # ── Step 3: Generate beautified Job Description PDF ──
        pdf_filename = f"Extracted_job_description_to_professional_JobPost_Resume_{pdf_number}.pdf"
        print(f"\n📄 Step 3: Generating professional Job Description PDF...")
        print(f"📁 PDF filename        : {pdf_filename}")

        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=A4,
                                rightMargin=2*cm, leftMargin=2*cm,
                                topMargin=2*cm, bottomMargin=2*cm)

        PRIMARY   = colors.HexColor("#0f3460")
        SECONDARY = colors.HexColor("#16213e")
        ACCENT    = colors.HexColor("#e94560")
        LIGHT     = colors.HexColor("#f5f5f5")
        GRAY      = colors.HexColor("#666666")
        WHITE     = colors.white

        title_style = ParagraphStyle("Title", fontSize=26, textColor=WHITE,
                                     fontName="Helvetica-Bold", alignment=TA_CENTER, spaceAfter=4)
        company_style = ParagraphStyle("Company", fontSize=10, textColor=colors.HexColor("#cccccc"),
                                       fontName="Helvetica", alignment=TA_CENTER, spaceAfter=2)
        section_style = ParagraphStyle("Section", fontSize=11, textColor=PRIMARY,
                                       fontName="Helvetica-Bold", spaceBefore=14, spaceAfter=4)
        body_style = ParagraphStyle("Body", fontSize=10, textColor=colors.HexColor("#2d2d2d"),
                                    fontName="Helvetica", leading=16, spaceAfter=4)
        bullet_style = ParagraphStyle("Bullet", fontSize=10, textColor=colors.HexColor("#2d2d2d"),
                                      fontName="Helvetica", leading=15, leftIndent=12, spaceAfter=2)
        footer_style = ParagraphStyle("Footer", fontSize=8, textColor=colors.HexColor("#aaaaaa"),
                                      fontName="Helvetica", alignment=TA_CENTER)

        story = []

        # ── Header banner ──
        job_title = job_data.get("job_title", "Job Position")
        company = job_data.get("company", "")
        contact = job_data.get("contact", {})
        contact_parts = [v for v in [contact.get("phone"), contact.get("email"), contact.get("location")] if v]
        contact_line = "  |  ".join(contact_parts) if contact_parts else "Contact details not provided"

        header_data = [
            [Paragraph(job_title, title_style)],
            [Paragraph(company, company_style)],
            [Paragraph(contact_line, company_style)]
        ]
        header_table = Table(header_data, colWidths=[17*cm])
        header_table.setStyle(TableStyle([
            ('BACKGROUND',    (0, 0), (-1, -1), PRIMARY),
            ('ALIGN',         (0, 0), (-1, -1), 'CENTER'),
            ('TOPPADDING',    (0, 0), (-1, -1), 18),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 18),
            ('LEFTPADDING',   (0, 0), (-1, -1), 10),
            ('RIGHTPADDING',  (0, 0), (-1, -1), 10),
        ]))
        story.append(header_table)
        story.append(Spacer(1, 0.4*cm))

        # ── Summary ──
        summary = job_data.get("summary", "")
        if summary:
            story.append(Paragraph("JOB SUMMARY", section_style))
            story.append(HRFlowable(width="100%", thickness=1.5, color=PRIMARY, spaceAfter=6))
            story.append(Paragraph(summary, body_style))
            story.append(Spacer(1, 0.2*cm))

        # ── Key Details ──
        salary = job_data.get("salary", "")
        experience = job_data.get("experience_required", "")
        working_hours = job_data.get("working_hours", "")
        if any([salary, experience, working_hours]):
            story.append(Paragraph("JOB DETAILS", section_style))
            story.append(HRFlowable(width="100%", thickness=1.5, color=PRIMARY, spaceAfter=6))
            details = []
            if salary:
                details.append(f"💰 Salary: {salary}")
            if experience:
                details.append(f"📅 Experience Required: {experience}")
            if working_hours:
                details.append(f"🕐 Working Hours: {working_hours}")
            detail_text = "  |  ".join(details)
            skill_box_data = [[Paragraph(detail_text, ParagraphStyle("DT", fontSize=10,
                                fontName="Helvetica", textColor=SECONDARY, leading=16))]]
            detail_table = Table(skill_box_data, colWidths=[17*cm])
            detail_table.setStyle(TableStyle([
                ('BACKGROUND',    (0, 0), (-1, -1), LIGHT),
                ('TOPPADDING',    (0, 0), (-1, -1), 8),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
                ('LEFTPADDING',   (0, 0), (-1, -1), 10),
                ('RIGHTPADDING',  (0, 0), (-1, -1), 10),
            ]))
            story.append(detail_table)
            story.append(Spacer(1, 0.2*cm))

        # ── Requirements ──
        requirements = job_data.get("requirements", [])
        if requirements:
            story.append(Paragraph("REQUIREMENTS", section_style))
            story.append(HRFlowable(width="100%", thickness=1.5, color=PRIMARY, spaceAfter=6))
            for req in requirements:
                story.append(Paragraph(f"• {req}", bullet_style))
            story.append(Spacer(1, 0.2*cm))

        # ── Skills ──
        skills = job_data.get("skills", [])
        if skills:
            story.append(Paragraph("SKILLS REQUIRED", section_style))
            story.append(HRFlowable(width="100%", thickness=1.5, color=PRIMARY, spaceAfter=6))
            skills_text = "  •  ".join(skills)
            skill_box_data = [[Paragraph(skills_text, ParagraphStyle("SK", fontSize=10,
                                fontName="Helvetica", textColor=SECONDARY, leading=16))]]
            skill_table = Table(skill_box_data, colWidths=[17*cm])
            skill_table.setStyle(TableStyle([
                ('BACKGROUND',    (0, 0), (-1, -1), LIGHT),
                ('TOPPADDING',    (0, 0), (-1, -1), 8),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
                ('LEFTPADDING',   (0, 0), (-1, -1), 10),
                ('RIGHTPADDING',  (0, 0), (-1, -1), 10),
            ]))
            story.append(skill_table)
            story.append(Spacer(1, 0.2*cm))

        # ── Qualifications ──
        qualifications = job_data.get("qualifications", [])
        if qualifications:
            story.append(Paragraph("QUALIFICATIONS", section_style))
            story.append(HRFlowable(width="100%", thickness=1.5, color=PRIMARY, spaceAfter=6))
            for qual in qualifications:
                story.append(Paragraph(f"• {qual}", bullet_style))
            story.append(Spacer(1, 0.2*cm))

        # ── Languages ──
        languages = job_data.get("languages", [])
        if languages:
            story.append(Paragraph("LANGUAGES", section_style))
            story.append(HRFlowable(width="100%", thickness=1.5, color=PRIMARY, spaceAfter=6))
            story.append(Paragraph("  •  ".join(languages), body_style))

        # ── Footer ──
        story.append(Spacer(1, 0.5*cm))
        story.append(HRFlowable(width="100%", thickness=0.5, color=colors.HexColor("#cccccc"), spaceAfter=6))
        story.append(Paragraph(
            f"Auto-generated Job Description by Groq AI  |  {datetime.datetime.now().strftime('%d %B %Y')}",
            footer_style
        ))

        doc.build(story)
        pdf_bytes = buffer.getvalue()
        pdf_base64 = base64.b64encode(pdf_bytes).decode('utf-8')
        print(f"✅ Job PDF generated successfully!")
        print(f"📦 PDF size            : {round(len(pdf_bytes) / 1024, 2)} KB")

        # ── Step 4: Store in ir_attachment ──
        print(f"\n💾 Step 4: Storing Job PDF in ir_attachment...")
        with connection.cursor() as cursor:
            cursor.execute("""
                INSERT INTO ir_attachment
                    (name, datas_fname, res_model, res_id, type, mimetype, db_datas, create_date, write_date)
                VALUES (%s, %s, %s, %s, %s, %s, %s, NOW(), NOW())
                RETURNING id
            """, [pdf_filename, pdf_filename, 'hr.job',
                  job_id, 'binary', 'application/pdf', pdf_base64])
            attachment_id = cursor.fetchone()[0]

        print(f"✅ Job PDF stored successfully!")
        print(f"📎 Filename            : {pdf_filename}")
        print(f"🔑 Attachment ID       : {attachment_id}")
        print(f"🔗 Linked to job_id    : {job_id}")
        print("=" * 55)
        print("🎉 JOB PDF GENERATION COMPLETE")
        print("=" * 55)

    except Exception as e:
        print("=" * 55)
        print(f"❌ JOB PDF GENERATION FAILED")
        print(f"🔑 job_id              : {job_id}")
        print(f"💥 Error               : {str(e)}")
        import traceback
        traceback.print_exc()
        print("=" * 55)

#==============================================================================================#
#=====================FUNCTION CALL USED IN CREATE JOB SEEKER BY VIDEO API=====================#
#==============================================================================================#


def process_video_to_resume(applicant_id):
    """
    Full pipeline for Quick Profile Video:
      1. Fetch video attachment from ir_attachment
      2. Transcribe via Groq Whisper → extracted_text
      3. Build Extracted_applicant_details PDF → store ONLY in hr_applicant voice_note fields
      4. Use Groq LLaMA to parse extracted_text → structured resume JSON
      5. Build Original Resume PDF  →  {name}_Original_Resume_{bm_code}
      6. Build Masked  Resume PDF   →  {name}_Masked_{bm_code}
      7. Insert both into ir_attachment  (video + original + masked = 3 attachments total)
    """
    import base64, tempfile, os, io, datetime, json

    from groq import Groq
    from django.db import connection
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.lib import colors
    from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer,
                                    HRFlowable, Table, TableStyle)
    from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT

    # ── colour palette ─────────────────────────────────────────────────────── #
    PRIMARY   = colors.HexColor("#1a1a2e")
    SECONDARY = colors.HexColor("#16213e")
    ACCENT    = colors.HexColor("#0f3460")
    LIGHT     = colors.HexColor("#f5f5f5")
    GRAY      = colors.HexColor("#666666")
    WHITE     = colors.white
    MASK_CLR  = colors.HexColor("#1a1a1a")

    def make_styles():
        return {
            "name":      ParagraphStyle("Name",     fontSize=26, textColor=WHITE,
                                        fontName="Helvetica-Bold",
                                        alignment=TA_CENTER, spaceAfter=4),
            "contact":   ParagraphStyle("Contact",  fontSize=9,
                                        textColor=colors.HexColor("#cccccc"),
                                        fontName="Helvetica",
                                        alignment=TA_CENTER, spaceAfter=2),
            "section":   ParagraphStyle("Section",  fontSize=11, textColor=PRIMARY,
                                        fontName="Helvetica-Bold",
                                        spaceBefore=14, spaceAfter=4),
            "body":      ParagraphStyle("Body",     fontSize=10,
                                        textColor=colors.HexColor("#2d2d2d"),
                                        fontName="Helvetica",
                                        leading=16, spaceAfter=4),
            "bullet":    ParagraphStyle("Bullet",   fontSize=10,
                                        textColor=colors.HexColor("#2d2d2d"),
                                        fontName="Helvetica",
                                        leading=15, leftIndent=12, spaceAfter=2),
            "job_title": ParagraphStyle("JobTitle", fontSize=10, textColor=ACCENT,
                                        fontName="Helvetica-Bold", spaceAfter=1),
            "sub":       ParagraphStyle("Sub",      fontSize=9,  textColor=GRAY,
                                        fontName="Helvetica",    spaceAfter=4),
            "footer":    ParagraphStyle("Footer",   fontSize=8,
                                        textColor=colors.HexColor("#aaaaaa"),
                                        fontName="Helvetica", alignment=TA_CENTER),
            "label":     ParagraphStyle("Label",    fontSize=9,
                                        textColor=colors.HexColor("#888888"),
                                        fontName="Helvetica-Bold",
                                        spaceBefore=14, spaceAfter=4),
            "mask_tag":  ParagraphStyle("MaskTag",  fontSize=10,
                                        textColor=colors.HexColor("#cccccc"),
                                        fontName="Helvetica-Bold",
                                        alignment=TA_CENTER, spaceAfter=2),
        }

    tmp_path = None
    try:
        # ════════════════════════════════════════════════════════════════════ #
        # STEP 1 – Fetch video from ir_attachment
        # ════════════════════════════════════════════════════════════════════ #
        print("\n" + "=" * 60)
        print(f"  🎬  QUICK PROFILE VIDEO PIPELINE STARTED")
        print(f"  📌  applicant_id  : {applicant_id}")
        print(f"  🕐  started at   : {datetime.datetime.now().strftime('%d %B %Y, %I:%M:%S %p')}")
        print("=" * 60)

        print("\n📂 STEP 1 — Fetching video from ir_attachment ...")
        print(f"   🔍 Querying ir_attachment for res_id={applicant_id}, res_model='hr.applicant'")
        print(f"   🔍 Filtering: mimetype ILIKE video OR .mp4 / .webm / .mov extensions")

        with connection.cursor() as cursor:
            cursor.execute("""
                SELECT id, name, datas_fname, db_datas
                FROM ir_attachment
                WHERE res_id = %s
                  AND res_model = 'hr.applicant'
                  AND (
                        mimetype ILIKE '%%video%%'
                     OR datas_fname ILIKE '%%.mp4'
                     OR datas_fname ILIKE '%%.webm'
                     OR datas_fname ILIKE '%%.mov'
                  )
                ORDER BY create_date DESC
                LIMIT 1
            """, [applicant_id])
            attachment = cursor.fetchone()

        if not attachment:
            print(f"   ⚠️  No video attachment found for applicant_id={applicant_id}")
            print(f"   ❌  Pipeline aborted — cannot proceed without video")
            return

        att_id, attachment_name, datas_fname, db_datas = attachment
        video_bytes = base64.b64decode(db_datas)
        ext         = os.path.splitext(datas_fname)[1].lower() or '.mp4'

        print(f"   ✅ Video attachment found!")
        print(f"      attachment_id : {att_id}")
        print(f"      file name     : {datas_fname}")
        print(f"      extension     : {ext}")
        print(f"      file size     : {round(len(video_bytes) / 1024, 2)} KB  "
              f"({round(len(video_bytes) / (1024*1024), 2)} MB)")
        print(f"      db_datas len  : {len(db_datas)} chars (base64)")

        # ════════════════════════════════════════════════════════════════════ #
        # STEP 2 – Groq Whisper transcription
        # ════════════════════════════════════════════════════════════════════ #
        print("\n🎤 STEP 2 — Transcribing video via Groq Whisper ...")
        print(f"   📝 Writing video bytes to temp file  (ext={ext}) ...")

        with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
            tmp.write(video_bytes)
            tmp_path = tmp.name

        print(f"   ✅ Temp file created  →  {tmp_path}")
        print(f"   🌐 Sending to Groq Whisper  model=whisper-large-v3 ...")
        print(f"   ⏳ Waiting for Groq Whisper response ...")

        client = Groq(api_key=settings.GROQ_API_KEY)
        with open(tmp_path, "rb") as audio_file:
            whisper_resp = client.audio.translations.create(
                model="whisper-large-v3",
                file=audio_file,
                response_format="text"
            )
        extracted_text = whisper_resp.strip()

        print(f"   ✅ Transcription received from Groq Whisper!")
        print(f"      total chars   : {len(extracted_text)}")
        print(f"      total words   : {len(extracted_text.split())}")
        print(f"      preview       : {extracted_text[:120]}{'...' if len(extracted_text) > 120 else ''}")

        # ════════════════════════════════════════════════════════════════════ #
        # STEP 3 – Build raw-transcription PDF
        #          Store ONLY in hr_applicant voice_note fields
        #          NOT inserted into ir_attachment
        # ════════════════════════════════════════════════════════════════════ #
        print("\n📄 STEP 3 — Building Extracted_applicant_details PDF ...")
        print(f"   📌 This PDF will be stored ONLY in hr_applicant.voice_note_pdf")
        print(f"   📌 It will NOT appear in ir_attachment (not in Odoo attachments panel)")

        pdf_number       = get_next_pdf_number()
        raw_pdf_filename = f"Extracted_applicant_details_{pdf_number}.pdf"
        styles_map       = make_styles()

        print(f"   🔢 pdf_number     : {pdf_number}")
        print(f"   📁 pdf_filename   : {raw_pdf_filename}")
        print(f"   🏗️  Building PDF story ...")

        raw_buffer = io.BytesIO()
        raw_doc    = SimpleDocTemplate(raw_buffer, pagesize=A4,
                                       rightMargin=2.5*cm, leftMargin=2.5*cm,
                                       topMargin=2.5*cm,  bottomMargin=2.5*cm)
        raw_story  = []
        raw_story.append(Spacer(1, 0.3*cm))
        raw_story.append(Paragraph("Applicant Details", ParagraphStyle(
            "T", fontSize=22, textColor=PRIMARY, alignment=TA_CENTER,
            fontName="Helvetica-Bold", spaceAfter=6)))
        raw_story.append(Paragraph("Auto-extracted via Groq Whisper AI", ParagraphStyle(
            "S", fontSize=10, textColor=GRAY, alignment=TA_CENTER,
            fontName="Helvetica", spaceAfter=4)))
        raw_story.append(Spacer(1, 0.2*cm))
        raw_story.append(HRFlowable(width="100%", thickness=2,
                                    color=PRIMARY, spaceAfter=10))
        now_str = datetime.datetime.now().strftime("%d %B %Y, %I:%M %p")
        raw_story.append(Paragraph("GENERATED ON", styles_map["label"]))
        raw_story.append(Paragraph(now_str, styles_map["body"]))
        raw_story.append(Paragraph("LANGUAGE OUTPUT", styles_map["label"]))
        raw_story.append(Paragraph("English (auto-translated by Groq Whisper AI)",
                                   styles_map["body"]))
        raw_story.append(Spacer(1, 0.3*cm))
        raw_story.append(HRFlowable(width="100%", thickness=0.5,
                                    color=colors.HexColor("#cccccc"), spaceAfter=14))
        raw_story.append(Paragraph("APPLICANT DETAILS", styles_map["label"]))
        raw_story.append(Spacer(1, 0.2*cm))

        para_count = 0
        for para in extracted_text.split("\n"):
            para = para.strip()
            if para:
                raw_story.append(Paragraph(para, styles_map["body"]))
                para_count += 1

        raw_story.append(Spacer(1, 0.5*cm))
        raw_story.append(HRFlowable(width="100%", thickness=0.5,
                                    color=colors.HexColor("#cccccc"), spaceAfter=8))
        raw_story.append(Paragraph(
            "Auto-generated by Groq Whisper AI. Please review before publishing.",
            styles_map["footer"]))

        print(f"   ✅ Story built  →  {para_count} paragraph(s) added from transcription")
        print(f"   🏗️  Rendering PDF to BytesIO buffer ...")

        raw_doc.build(raw_story)
        raw_pdf_bytes  = raw_buffer.getvalue()
        raw_pdf_base64 = base64.b64encode(raw_pdf_bytes).decode('utf-8')

        print(f"   ✅ PDF rendered successfully!")
        print(f"      PDF size      : {round(len(raw_pdf_bytes) / 1024, 2)} KB")
        print(f"      base64 length : {len(raw_pdf_base64)} chars")
        print(f"   💾 Updating hr_applicant voice_note fields ...")
        print(f"      SET voice_note_content      = <transcribed text ({len(extracted_text)} chars)>")
        print(f"      SET voice_note_pdf          = <base64 PDF ({len(raw_pdf_base64)} chars)>")
        print(f"      SET voice_note_pdf_filename = '{raw_pdf_filename}'")
        print(f"      WHERE id = {applicant_id}")

        with connection.cursor() as cursor:
            cursor.execute("""
                UPDATE hr_applicant
                SET voice_note_content      = %s,
                    voice_note_pdf          = %s,
                    voice_note_pdf_filename = %s
                WHERE id = %s
            """, [extracted_text, raw_pdf_base64, raw_pdf_filename, applicant_id])

        print(f"   ✅ hr_applicant voice_note fields updated successfully!")
        print(f"      voice_note_pdf_filename = '{raw_pdf_filename}'  (NOT in ir_attachment)")

        # ════════════════════════════════════════════════════════════════════ #
        # STEP 4 – Groq LLaMA → structured resume JSON
        # ════════════════════════════════════════════════════════════════════ #
        print("\n🤖 STEP 4 — Parsing transcription with Groq LLaMA 70B ...")
        print(f"   📝 Input text length : {len(extracted_text)} chars")
        print(f"   🌐 Sending to Groq   model=openai/gpt-oss-120b  max_tokens=1000")
        print(f"   ⏳ Waiting for Groq LLaMA response ...")

        prompt = f"""
You are a professional resume writer. Convert the following extracted spoken/applicant details into a clean, structured professional resume/CV in JSON format.

Extracted Text:
\"\"\"{extracted_text}\"\"\"

Return ONLY a valid JSON object with this exact structure (no extra text, no markdown):
{{
  "name": "Candidate Name or Unknown",
  "contact": {{
    "phone": "",
    "email": "",
    "location": ""
  }},
  "summary": "2-3 sentence professional summary based on the text",
  "experience": [
    {{
      "title": "Job Title",
      "company": "Company Name",
      "duration": "Duration",
      "responsibilities": ["responsibility 1", "responsibility 2"]
    }}
  ],
  "skills": ["skill1", "skill2", "skill3"],
  "education": [
    {{
      "degree": "Degree Name",
      "institution": "Institution",
      "year": "Year"
    }}
  ],
  "languages": ["English"]
}}

If any field is not mentioned, use empty string or empty list. Do NOT invent false information.
"""
        llm_resp = client.chat.completions.create(
            model="openai/gpt-oss-120b",
            messages=[{"role": "user", "content": prompt}],
            max_tokens=1000
        )

        raw_json = llm_resp.choices[0].message.content.strip()
        print(f"   ✅ Groq LLaMA responded!")
        print(f"      raw response length : {len(raw_json)} chars")
        print(f"      raw preview         : {raw_json[:80]}{'...' if len(raw_json) > 80 else ''}")

        if raw_json.startswith("```"):
            print(f"   🔧 Stripping markdown code fences from response ...")
            raw_json = raw_json.split("```")[1]
            if raw_json.startswith("json"):
                raw_json = raw_json[4:]

        print(f"   🔧 Parsing JSON ...")
        resume_data    = json.loads(raw_json.strip())
        candidate_name = resume_data.get("name", "Unknown") or "Unknown"
        skills_found   = resume_data.get("skills", [])
        exp_found      = resume_data.get("experience", [])
        edu_found      = resume_data.get("education", [])
        lang_found     = resume_data.get("languages", [])
        contact_found  = resume_data.get("contact", {})

        print(f"   ✅ JSON parsed successfully!")
        print(f"      name       : {candidate_name}")
        print(f"      phone      : {contact_found.get('phone') or 'N/A'}")
        print(f"      email      : {contact_found.get('email') or 'N/A'}")
        print(f"      location   : {contact_found.get('location') or 'N/A'}")
        print(f"      skills     : {skills_found}")
        print(f"      experience : {len(exp_found)} entr{'y' if len(exp_found)==1 else 'ies'}")
        print(f"      education  : {len(edu_found)} entr{'y' if len(edu_found)==1 else 'ies'}")
        print(f"      languages  : {lang_found}")

        # ════════════════════════════════════════════════════════════════════ #
        # STEP 5 – Helper: build resume story
        # ════════════════════════════════════════════════════════════════════ #
        def _build_resume_story(rd, bm_code, is_masked=False):
            s       = make_styles()
            story   = []
            c_name  = rd.get("name", "Unknown") or "Unknown"
            contact = rd.get("contact", {})
            contact_parts = [v for v in [
                contact.get("phone"),
                contact.get("email"),
                contact.get("location")
            ] if v]

            if is_masked:
                mask_bar_data = [[
                    Paragraph("  " * 30, ParagraphStyle(
                        "MaskBar", fontSize=22, textColor=MASK_CLR,
                        backColor=MASK_CLR, fontName="Helvetica-Bold",
                        alignment=TA_CENTER, spaceAfter=2))
                ]]
                mask_bar_table = Table(mask_bar_data, colWidths=[17*cm])
                mask_bar_table.setStyle(TableStyle([
                    ('BACKGROUND',    (0, 0), (-1, -1), MASK_CLR),
                    ('TOPPADDING',    (0, 0), (-1, -1), 14),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 14),
                ]))
                safe_contact_parts = []
                if contact.get("phone"):
                    safe_contact_parts.append("**********")
                if contact.get("email"):
                    safe_contact_parts.append("**********@******.***")
                if contact.get("location"):
                    safe_contact_parts.append(contact["location"])
                contact_line = "  |  ".join(safe_contact_parts) if safe_contact_parts \
                               else "Contact details redacted"
                bm_line = f"BM Code : {bm_code}"
                header_data = [
                    [mask_bar_table],
                    [Paragraph(contact_line, s["contact"])],
                    [Paragraph(bm_line,      s["mask_tag"])],
                ]
                header_table = Table(header_data, colWidths=[17*cm])
                header_table.setStyle(TableStyle([
                    ('BACKGROUND',    (0, 0), (-1, -1), PRIMARY),
                    ('ALIGN',         (0, 0), (-1, -1), 'CENTER'),
                    ('TOPPADDING',    (0, 0), (-1, -1), 4),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 14),
                    ('LEFTPADDING',   (0, 0), (-1, -1), 10),
                    ('RIGHTPADDING',  (0, 0), (-1, -1), 10),
                ]))
            else:
                contact_line = "  |  ".join(contact_parts) \
                               if contact_parts else "Contact details not provided"
                header_data  = [
                    [Paragraph(c_name,       s["name"])],
                    [Paragraph(contact_line, s["contact"])],
                ]
                header_table = Table(header_data, colWidths=[17*cm])
                header_table.setStyle(TableStyle([
                    ('BACKGROUND',    (0, 0), (-1, -1), PRIMARY),
                    ('ALIGN',         (0, 0), (-1, -1), 'CENTER'),
                    ('TOPPADDING',    (0, 0), (-1, -1), 18),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 18),
                    ('LEFTPADDING',   (0, 0), (-1, -1), 10),
                    ('RIGHTPADDING',  (0, 0), (-1, -1), 10),
                    ('ROUNDEDCORNERS', [6]),
                ]))

            story.append(header_table)
            story.append(Spacer(1, 0.4*cm))

            summary = rd.get("summary", "")
            if summary:
                story.append(Paragraph("PROFESSIONAL SUMMARY", s["section"]))
                story.append(HRFlowable(width="100%", thickness=1.5, color=PRIMARY, spaceAfter=6))
                story.append(Paragraph(summary, s["body"]))
                story.append(Spacer(1, 0.2*cm))

            skills = rd.get("skills", [])
            if skills:
                story.append(Paragraph("SKILLS", s["section"]))
                story.append(HRFlowable(width="100%", thickness=1.5, color=PRIMARY, spaceAfter=6))
                skill_box = [[Paragraph("  •  ".join(skills), ParagraphStyle(
                    "SK", fontSize=10, fontName="Helvetica",
                    textColor=SECONDARY, leading=16))]]
                skill_table = Table(skill_box, colWidths=[17*cm])
                skill_table.setStyle(TableStyle([
                    ('BACKGROUND',    (0, 0), (-1, -1), LIGHT),
                    ('TOPPADDING',    (0, 0), (-1, -1), 8),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
                    ('LEFTPADDING',   (0, 0), (-1, -1), 10),
                    ('RIGHTPADDING',  (0, 0), (-1, -1), 10),
                ]))
                story.append(skill_table)
                story.append(Spacer(1, 0.2*cm))

            experience = rd.get("experience", [])
            if experience:
                story.append(Paragraph("WORK EXPERIENCE", s["section"]))
                story.append(HRFlowable(width="100%", thickness=1.5, color=PRIMARY, spaceAfter=6))
                for exp in experience:
                    story.append(Paragraph(exp.get("title", ""), s["job_title"]))
                    story.append(Paragraph(
                        f"{exp.get('company','')}  |  {exp.get('duration','')}",
                        s["sub"]))
                    for resp in exp.get("responsibilities", []):
                        story.append(Paragraph(f"• {resp}", s["bullet"]))
                    story.append(Spacer(1, 0.2*cm))

            education = rd.get("education", [])
            if education:
                story.append(Paragraph("EDUCATION", s["section"]))
                story.append(HRFlowable(width="100%", thickness=1.5, color=PRIMARY, spaceAfter=6))
                for edu in education:
                    story.append(Paragraph(edu.get("degree", ""), s["job_title"]))
                    story.append(Paragraph(
                        f"{edu.get('institution','')}  |  {edu.get('year','')}",
                        s["sub"]))

            languages = rd.get("languages", [])
            if languages:
                story.append(Spacer(1, 0.2*cm))
                story.append(Paragraph("LANGUAGES", s["section"]))
                story.append(HRFlowable(width="100%", thickness=1.5, color=PRIMARY, spaceAfter=6))
                story.append(Paragraph("  •  ".join(languages), s["body"]))

            story.append(Spacer(1, 0.5*cm))
            story.append(HRFlowable(width="100%", thickness=0.5,
                                    color=colors.HexColor("#cccccc"), spaceAfter=6))
            label = "Masked Resume" if is_masked else "Original Resume"
            story.append(Paragraph(
                f"Auto-generated {label} by Groq AI  |  "
                f"{datetime.datetime.now().strftime('%d %B %Y')}",
                s["footer"]))
            return story

        # ════════════════════════════════════════════════════════════════════ #
        # STEP 6 – Build ORIGINAL resume PDF
        # ════════════════════════════════════════════════════════════════════ #
        bm_code = applicant_id

        print(f"\n📄 STEP 6 — Building ORIGINAL Resume PDF ...")
        print(f"   📌 bm_code         : {bm_code}  (applicant_id)")
        print(f"   📌 candidate_name  : {candidate_name}")

        orig_display_name = f"{candidate_name}_Original_Resume_{bm_code}"
        orig_filename     = f"{orig_display_name}.pdf"

        print(f"   📁 display name    : {orig_display_name}")
        print(f"   📁 filename        : {orig_filename}")
        print(f"   🏗️  Rendering Original Resume PDF ...")

        orig_buffer = io.BytesIO()
        orig_doc    = SimpleDocTemplate(orig_buffer, pagesize=A4,
                                        rightMargin=2*cm, leftMargin=2*cm,
                                        topMargin=2*cm,   bottomMargin=2*cm)
        orig_doc.build(_build_resume_story(resume_data, bm_code, is_masked=False))
        orig_pdf_bytes  = orig_buffer.getvalue()
        orig_pdf_base64 = base64.b64encode(orig_pdf_bytes).decode('utf-8')

        print(f"   ✅ Original Resume PDF rendered!")
        print(f"      PDF size      : {round(len(orig_pdf_bytes) / 1024, 2)} KB")
        print(f"      base64 length : {len(orig_pdf_base64)} chars")

        # ════════════════════════════════════════════════════════════════════ #
        # STEP 7 – Build MASKED resume PDF
        # ════════════════════════════════════════════════════════════════════ #
        print(f"\n🎭 STEP 7 — Building MASKED Resume PDF ...")
        print(f"   📌 bm_code         : {bm_code}")
        print(f"   📌 candidate_name  : {candidate_name}  (will be blacked out in PDF)")

        masked_display_name = f"{candidate_name}_Masked_{bm_code}"
        masked_filename     = f"{masked_display_name}.pdf"

        print(f"   📁 display name    : {masked_display_name}")
        print(f"   📁 filename        : {masked_filename}")
        print(f"   🏗️  Rendering Masked Resume PDF ...")
        print(f"   🔒 Name row        → solid black bar")
        print(f"   🔒 Phone/Email     → redacted with ***")
        print(f"   🔒 BM Code shown   → BM Code : {bm_code}")

        masked_buffer = io.BytesIO()
        masked_doc    = SimpleDocTemplate(masked_buffer, pagesize=A4,
                                          rightMargin=2*cm, leftMargin=2*cm,
                                          topMargin=2*cm,   bottomMargin=2*cm)
        masked_doc.build(_build_resume_story(resume_data, bm_code, is_masked=True))
        masked_pdf_bytes  = masked_buffer.getvalue()
        masked_pdf_base64 = base64.b64encode(masked_pdf_bytes).decode('utf-8')

        print(f"   ✅ Masked Resume PDF rendered!")
        print(f"      PDF size      : {round(len(masked_pdf_bytes) / 1024, 2)} KB")
        print(f"      base64 length : {len(masked_pdf_base64)} chars")

        # ════════════════════════════════════════════════════════════════════ #
        # STEP 8 – Store both PDFs in ir_attachment
        #          Final count: video(1) + original(1) + masked(1) = 3 total
        # ════════════════════════════════════════════════════════════════════ #
        print(f"\n💾 STEP 8 — Storing both PDFs into ir_attachment ...")
        print(f"   📌 res_model = 'hr.applicant'")
        print(f"   📌 res_id    = {applicant_id}")

        with connection.cursor() as cursor:
            # ── original ──
            print(f"\n   📥 Inserting ORIGINAL Resume into ir_attachment ...")
            print(f"      name       : {orig_display_name}")
            print(f"      datas_fname: {orig_filename}")
            print(f"      mimetype   : application/pdf")
            cursor.execute("""
                INSERT INTO ir_attachment
                    (name, datas_fname, res_model, res_id, type, mimetype,
                     db_datas, res_name, create_date, write_date)
                VALUES (%s, %s, 'hr.applicant', %s, 'binary', 'application/pdf',
                        %s, %s, NOW(), NOW())
                RETURNING id
            """, [orig_display_name, orig_filename,
                  applicant_id, orig_pdf_base64, orig_display_name])
            orig_att_id = cursor.fetchone()[0]
            print(f"      ✅ ORIGINAL inserted!  attachment_id = {orig_att_id}")

            # ── masked ──
            print(f"\n   📥 Inserting MASKED Resume into ir_attachment ...")
            print(f"      name       : {masked_display_name}")
            print(f"      datas_fname: {masked_filename}")
            print(f"      mimetype   : application/pdf")
            cursor.execute("""
                INSERT INTO ir_attachment
                    (name, datas_fname, res_model, res_id, type, mimetype,
                     db_datas, res_name, create_date, write_date)
                VALUES (%s, %s, 'hr.applicant', %s, 'binary', 'application/pdf',
                        %s, %s, NOW(), NOW())
                RETURNING id
            """, [masked_display_name, masked_filename,
                  applicant_id, masked_pdf_base64, masked_display_name])
            masked_att_id = cursor.fetchone()[0]
            print(f"      ✅ MASKED inserted!    attachment_id = {masked_att_id}")

        print(f"\n" + "=" * 60)
        print(f"  🎉  QUICK PROFILE VIDEO PIPELINE COMPLETE")
        print(f"  📌  applicant_id       : {applicant_id}")
        print(f"  📎  video attachment   : already stored (step 0 in API)")
        print(f"  📎  original PDF id   : {orig_att_id}  →  {orig_filename}")
        print(f"  📎  masked PDF id     : {masked_att_id}  →  {masked_filename}")
        print(f"  📋  voice_note_pdf    : {raw_pdf_filename}  (in hr_applicant only)")
        print(f"  🕐  finished at       : {datetime.datetime.now().strftime('%d %B %Y, %I:%M:%S %p')}")
        print("=" * 60 + "\n")

    except Exception as e:
        print("\n" + "=" * 60)
        print(f"  ❌  PIPELINE FAILED")
        print(f"  📌  applicant_id : {applicant_id}")
        print(f"  💥  error        : {str(e)}")
        print(f"  🕐  failed at    : {datetime.datetime.now().strftime('%d %B %Y, %I:%M:%S %p')}")
        print("=" * 60)
        import traceback; traceback.print_exc()
        print("=" * 60 + "\n")

    finally:
        if tmp_path and os.path.exists(tmp_path):
            os.remove(tmp_path)
            print(f"  🧹  Temp file cleaned up  →  {tmp_path}")



            
@api_view(["POST"])
def create_job_seeker_by_video(request):
    data = request.data

    phone_number = data.get("phone_number")
    user_id = clean_value(data.get("user_id", ''))
    companyId = clean_value(data.get("company_id", ''))

    video_file = request.FILES.get("video")

    video_base64 = None
    video_filename = None

    if video_file:
        video_base64 = base64.b64encode(video_file.read()).decode('utf-8')
        video_filename = video_file.name

    if not phone_number:
        return JsonResponse(
            {"status": "error", "message": "phone_number is required"},
            status=400
        )

    common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")
    uid = common.authenticate(odoo_db, odoo_username, odoo_password, {})

    if not uid:
        return JsonResponse(
            {"status": "error", "message": "Odoo Authentication Failed"},
            status=500
        )

    models = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/object")

    password = str(phone_number)
    email = f'{phone_number}@gmail.com'

    if not user_id:
        existing_user = models.execute_kw(odoo_db, uid, odoo_password,
                                          'res.users', 'search', [[['login', '=', phone_number]]], {'limit': 1})

        if existing_user:
            return JsonResponse(
                {"status": "error", "message": "Phone number already exists"},
                status=400
            )

        partner_id = models.execute_kw(
            odoo_db, uid, odoo_password,
            'res.partner', 'create',
            [{
                'name': phone_number,
                'phone': phone_number,
                'email': email, 'is_job_seeker': True
            }]
        )

        portal_group = models.execute_kw(
            odoo_db, uid, odoo_password,
            'ir.model.data', 'xmlid_to_res_id',
            ['base.group_portal']
        )
        job_seeker_group = models.execute_kw(
            odoo_db, uid, odoo_password,
            'ir.model.data', 'xmlid_to_res_id',
            ['job_seekers.group_job_seeker']
        )
        user_vals = {
                'name': phone_number,
                'login': phone_number,
                'partner_id': partner_id,
                'groups_id': [(6, 0, [portal_group, job_seeker_group])],
                "password": password,
            }
        if companyId:
            user_vals['company_id'] = int(companyId)
            user_vals['company_ids'] = [(4,int(companyId))]
        user_id = models.execute_kw(
            odoo_db, uid, odoo_password,
            'res.users', 'create',
            [user_vals]
        )
        models.execute_kw(
            odoo_db, uid, odoo_password,
            'res.partner', 'write',
            [[partner_id], {'user_id': user_id}]
        )

    partner_id = ''
    company_id = ''
    if user_id:
        user_data = models.execute_kw(
            odoo_db, uid, odoo_password,
            'res.users', 'read',
            [int(user_id)],  # make sure it's int
            {'fields': ['partner_id', 'company_id']}
        )
        if user_data:
            partner_id = user_data[0]['partner_id'][0]
            company_id = user_data[0]['company_id'][0]

    name = 'Resume Video'
    applicant_vals = {
        'name': name,
        'partner_id': partner_id,
        'email_from': email,
        'partner_phone': phone_number,
        'company_id': companyId if companyId else companyId
    }

    with connection.cursor() as cursor:

        # 1️⃣ Get or Create "Shortlisted" Stage
        stage_query = """
                    SELECT id FROM hr_recruitment_stage
                    WHERE LOWER(name) = LOWER(%s)
                    LIMIT 1
                """
        cursor.execute(stage_query, ["Applied"])
        stage = cursor.fetchone()

        if not stage:
            insert_stage_query = """
                        INSERT INTO hr_recruitment_stage (name, create_date)
                        VALUES (%s, %s)
                        RETURNING id
                    """
            cursor.execute(insert_stage_query, [
                "Applied",
                timezone.now()
            ])
            stage_id = cursor.fetchone()[0]
            applicant_vals['stage_id'] = stage_id
        else:
            stage_id = stage[0]
            applicant_vals['stage_id'] = stage_id
    applicant_id = models.execute_kw(
        odoo_db, uid, odoo_password,
        'hr.applicant', 'create',
        [applicant_vals]
    )
    applicant_id = int(applicant_id)
    if video_base64:
        mimetype = video_file.content_type
        original_display_name = f"Resume_video_{video_filename}"

        with connection.cursor() as cursor:
            cursor.execute(
                """INSERT INTO ir_attachment
                (name, datas_fname, res_model, res_id, type, mimetype,db_datas,res_name)
                VALUES (%s, %s, %s, %s, 'binary', %s, %s, %s)""",
                (original_display_name,video_filename,"hr.applicant",applicant_id,
                    mimetype,video_base64,name),
            )
     
        if video_base64:
            process_video_to_resume(int(applicant_id))
        




    return JsonResponse({
        "status": "success",
        "message": "Application submitted successfully", 'phone_number': phone_number, 'password': password,
        'applicant_id':applicant_id
    })






#----------------------------------------------------------------------------------------------------#
#=================================EXTRACT TEXT FROM VIDEO API=========================================#
#----------------------------------------------------------------------------------------------------#

import tempfile
import os
import io
from datetime import datetime
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, HRFlowable
from reportlab.lib.enums import TA_LEFT, TA_CENTER
#from django.http import FileResponse
import threading
from groq import Groq
from django.conf import settings
from rest_framework.decorators import api_view, parser_classes
from rest_framework.parsers import MultiPartParser
from rest_framework.response import Response
from rest_framework import status


SUPPORTED_EXTENSIONS = [".mp4", ".mov", ".avi", ".mkv", ".webm",
                        ".mp3", ".wav", ".m4a", ".ogg", ".flac"]
MAX_FILE_SIZE_MB = 25
# Running counter for PDF numbering (thread-safe)
_pdf_counter_lock = threading.Lock()
_pdf_counter = 0

def get_next_pdf_number():
    global _pdf_counter
    with _pdf_counter_lock:
        _pdf_counter += 1
        return _pdf_counter

@api_view(['POST'])
@parser_classes([MultiPartParser])
#@permission_classes([AllowAny])
def transcribe_job_description(request):
    """
    POST /api/transcribe-job-description/
    Accepts a video or audio file, transcribes and translates to English using Groq Whisper.
    Returns extracted job description as JSON.
    """

    bm_code = request.data.get('bm_code')
    job_id = request.data.get('job_id')
    print("=" * 55)
    print("🚀 API HIT: transcribe_job_description")
    print("=" * 55)




    if not bm_code and not job_id:
        print("❌ Neither bm_code nor job_id provided")
        return Response({
            "success": False,
            "message": "Either bm_code or job_id is required."
        }, status=status.HTTP_400_BAD_REQUEST)

    if bm_code:
        print(f"🔑 bm_code received  : {bm_code}")
    if job_id:
        print(f"🔑 job_id received   : {job_id}")




    # Save to temp file and send to Groq
    try:
        import base64
        from django.db import connection

        print(f"\n🔍 Fetching video file from ir_attachment...")

        with connection.cursor() as cursor:

            if bm_code:
                # ── bm_code path: look up hr_applicant ──
                cursor.execute("SELECT id FROM hr_applicant WHERE bm_code = %s", [bm_code])
                applicant = cursor.fetchone()

                if not applicant:
                    return Response({
                        "success": False,
                        "message": f"No applicant found with bm_code: {bm_code}"
                    }, status=status.HTTP_404_NOT_FOUND)

                res_id = applicant[0]
                res_model = 'hr.applicant'
                print(f"✅ Applicant found   : id={res_id}")

            else:
                # ── job_id path: look up hr_job ──
                cursor.execute("SELECT id FROM hr_job WHERE id = %s", [job_id])
                job = cursor.fetchone()

                if not job:
                    return Response({
                        "success": False,
                        "message": f"No job found with job_id: {job_id}"
                    }, status=status.HTTP_404_NOT_FOUND)

                res_id = job[0]
                res_model = 'hr.job'
                print(f"✅ Job found         : id={res_id}")

            #Fetch the video attachment (works for both models)
            cursor.execute("""
                SELECT id, name, datas_fname, db_datas
                FROM ir_attachment
                WHERE res_id = %s
                AND res_model = %s
                AND (
                    mimetype ILIKE '%%video%%'
                    OR mimetype = 'application/octet-stream'
                    OR datas_fname ILIKE '%%.mp4'
                    OR datas_fname ILIKE '%%.webm'
                    OR datas_fname ILIKE '%%.mov'
                    OR name ILIKE '%%video%%'
                )
                ORDER BY create_date DESC
                LIMIT 1
            """, [res_id, res_model])

            attachment = cursor.fetchone()


            if not attachment:
                identifier = f"bm_code: {bm_code}" if bm_code else f"job_id: {job_id}"
                return Response({
                    "success": False,
                    "message": f"No video file found in ir_attachment for {identifier}"
                }, status=status.HTTP_404_NOT_FOUND)

            video_attachment_id, attachment_name, datas_fname, db_datas = attachment
            print(f"✅ Video file found  : {attachment_name}")
            print(f"✅ Video attachment ID: {video_attachment_id}")

            # ir_attachment can store files on disk (store_fname) or in db (db_datas)
            ## ir_attachment can store files on disk (store_fname) or in db (db_datas)
            if db_datas:
                video_bytes = base64.b64decode(db_datas)
            else:
                # Fallback: binary field stored directly in hr_job.job_video as base64
                print("⚠️  db_datas is NULL in ir_attachment, trying hr_job.job_video column fallback...")
                if job_id:
                    cursor.execute("""
                        SELECT encode(job_video, 'base64') 
                        FROM hr_job 
                        WHERE id = %s
                    """, [res_id])
                    job_video_row = cursor.fetchone()
                    if job_video_row and job_video_row[0]:
                        video_bytes = base64.b64decode(job_video_row[0])
                        print("✅ Video loaded from hr_job.job_video column")
                    else:
                        return Response({
                            "success": False,
                            "message": f"No video data found in hr_job.job_video for job_id: {job_id}"
                        }, status=status.HTTP_404_NOT_FOUND)
                else:
                    return Response({
                        "success": False,
                        "message": "Video file data is not stored in db_datas and no fallback available."
                    }, status=status.HTTP_400_BAD_REQUEST)

            fname = datas_fname or attachment_name or 'video.mp4'
            ext = os.path.splitext(fname)[1].lower() or '.mp4'

        print("\n📝 Saving video to temp location...")
        with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
            tmp.write(video_bytes)
            tmp_path = tmp.name
            print(f"✅ Temp file saved   : {tmp_path}")
            print("\n📤 Sending to Groq Whisper API...")

        client = Groq(api_key=settings.GROQ_API_KEY)

        with open(tmp_path, "rb") as audio_file:
            response = client.audio.translations.create(
                model="whisper-large-v3",
                file=audio_file,
                response_format="text"
            )

        extracted_text = response.strip()
        print("✅ Groq responded successfully!")
        print("─" * 55)
        print("📝 EXTRACTED TEXT:")
        print(extracted_text)
        print("─" * 55)
        print(f"📏 Characters : {len(extracted_text)}")
        print(f"📊 Words      : {len(extracted_text.split())}")
        # Generate PDF in memory
        print("\n📄 Generating PDF...")
        pdf_number = get_next_pdf_number()

        pdf_filename = f"Extracted_job_description_{pdf_number}.pdf"

        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=A4,
                                rightMargin=2.5*cm, leftMargin=2.5*cm,
                                topMargin=2.5*cm, bottomMargin=2.5*cm)
        styles = getSampleStyleSheet()

        title_style = ParagraphStyle("T", parent=styles["Title"], fontSize=22,
                                     textColor=colors.HexColor("#1a1a2e"),
                                     alignment=TA_CENTER, fontName="Helvetica-Bold", spaceAfter=6)
        subtitle_style = ParagraphStyle("S", parent=styles["Normal"], fontSize=10,
                                        textColor=colors.HexColor("#666666"),
                                        alignment=TA_CENTER, fontName="Helvetica", spaceAfter=4)
        label_style = ParagraphStyle("L", parent=styles["Normal"], fontSize=9,
                                     textColor=colors.HexColor("#888888"),
                                     fontName="Helvetica-Bold", spaceBefore=14, spaceAfter=4)
        body_style = ParagraphStyle("B", parent=styles["Normal"], fontSize=11,
                                    textColor=colors.HexColor("#2d2d2d"),
                                    fontName="Helvetica", leading=18, spaceAfter=10, alignment=TA_LEFT)
        footer_style = ParagraphStyle("F", parent=styles["Normal"], fontSize=8,
                                      textColor=colors.HexColor("#aaaaaa"),
                                      fontName="Helvetica", alignment=TA_CENTER)

        story = []
        story.append(Spacer(1, 0.3*cm))
        story.append(Paragraph("Job Description", title_style))
        story.append(Paragraph("Auto-extracted via Groq Whisper AI", subtitle_style))
        story.append(Spacer(1, 0.2*cm))
        story.append(HRFlowable(width="100%", thickness=2, color=colors.HexColor("#1a1a2e"), spaceAfter=10))

        now = datetime.now().strftime("%d %B %Y, %I:%M %p")
        story.append(Paragraph("GENERATED ON", label_style))
        story.append(Paragraph(now, body_style))
        story.append(Paragraph("LANGUAGE OUTPUT", label_style))
        story.append(Paragraph("English (auto-translated by Groq Whisper AI)", body_style))
        story.append(Spacer(1, 0.3*cm))
        story.append(HRFlowable(width="100%", thickness=0.5, color=colors.HexColor("#cccccc"), spaceAfter=14))
        story.append(Paragraph("JOB DESCRIPTION", label_style))
        story.append(Spacer(1, 0.2*cm))

        for para in extracted_text.split("\n"):
            para = para.strip()
            if para:
                story.append(Paragraph(para, body_style))

        story.append(Spacer(1, 0.5*cm))
        story.append(HRFlowable(width="100%", thickness=0.5, color=colors.HexColor("#cccccc"), spaceAfter=8))
        story.append(Paragraph("Auto-generated by Groq Whisper AI. Please review before publishing.", footer_style))

        doc.build(story)
        pdf_bytes = buffer.getvalue()

        print(f"\n💾 Storing PDF in ir_attachment for bm_code: {bm_code}...")

        pdf_base64 = base64.b64encode(pdf_bytes).decode('utf-8')

        with connection.cursor() as cursor:
            # Check if PDF already exists
            cursor.execute("""
                SELECT id, name FROM ir_attachment
                WHERE res_id = %s
                AND res_model = %s
                AND mimetype = 'application/pdf'
                AND datas_fname ILIKE '%%Extracted_job_description%%'
                LIMIT 1
            """, [res_id, res_model])

            existing_pdf = cursor.fetchone()

            if existing_pdf:
                existing_attachment_id, existing_name = existing_pdf
                print(f"⚠️  PDF already exists: {existing_name} (attachment_id={existing_attachment_id})")
                identifier_key = "bm_code" if bm_code else "job_id"
                identifier_val = bm_code if bm_code else job_id
                return Response({
                    "success": False,
                    "message": "Extracted PDF document for that video file already exists.",
                    "existing_pdf_filename": existing_name,
                    "existing_attachment_id": existing_attachment_id,
                    identifier_key: identifier_val
                }, status=status.HTTP_400_BAD_REQUEST)

            # Insert PDF as a NEW attachment
            cursor.execute("""
                INSERT INTO ir_attachment 
                    (name, datas_fname, res_model, res_id, type, mimetype, db_datas, create_date, write_date)
                VALUES 
                    (%s, %s, %s, %s, %s, %s, %s, NOW(), NOW())
                RETURNING id
            """, [
                pdf_filename,
                pdf_filename,
                res_model,
                res_id,
                'binary',
                'application/pdf',
                pdf_base64
            ])
            attachment_id = cursor.fetchone()[0]
            print(f"✅ PDF stored in ir_attachment: attachment_id={attachment_id}")

            if bm_code:
                # Update hr_applicant fields
                print(f"\n📝 Updating hr_applicant fields for bm_code: {bm_code}...")
                cursor.execute("""
                    UPDATE hr_applicant
                    SET
                        voice_note_content = %s,
                        voice_note_pdf = %s,
                        voice_note_pdf_filename = %s
                    WHERE bm_code = %s
                """, [
                    extracted_text,
                    pdf_base64,
                    pdf_filename,
                    bm_code
                ])
                print(f"✅ hr_applicant updated successfully")

            else:
                # Update hr_job fields
                print(f"\n📝 Updating hr_job fields for job_id: {job_id}...")
                cursor.execute("""
                    UPDATE hr_job
                    SET
                        transcribed_voice_note_content = %s,
                        transcribed_voice_note_pdf = %s,
                        transcribed_voice_note_pdf_filename = %s
                    WHERE id = %s
                """, [
                    extracted_text,
                    pdf_base64,
                    pdf_filename,
                    res_id
                ])
                print(f"✅ hr_job updated successfully")


        identifier_key = "bm_code" if bm_code else "job_id"
        identifier_val = bm_code if bm_code else job_id
        table_updated = "hr_applicant" if bm_code else "hr_job"

        return Response({
            "success": True,
            "transcription": "Extracted Successfully",
            "extracted_job_description": extracted_text,
            "pdf_filename": pdf_filename,
            identifier_key: identifier_val,
            "attachment_id": attachment_id,
            "message": f"PDF stored in ir_attachment and {table_updated} updated successfully."
        }, status=status.HTTP_200_OK)

    except Exception as e:
        print(f"❌ ERROR: {str(e)}")
        return Response({
            "success": False,
            "message": f"Transcription failed: {str(e)}"
        }, status=status.HTTP_500_INTERNAL_SERVER_ERROR)

    finally:
        # Always clean up temp file
        if 'tmp_path' in locals() and os.path.exists(tmp_path):
            os.remove(tmp_path)
            print(f"🗑️  Temp file deleted")
            print("=" * 55)

@api_view(['POST'])
def updateApplicantProfile(request):

    applicant_id = request.data.get('applicant_id')

    if not applicant_id:
        return Response({
            "status": False,
            "message": "applicant_id is required"
        }, status=400)

    fields = {
        "partner_name": request.data.get('applicant_name'),
        "name": request.data.get('applicant_name'),
        "email_from": request.data.get('email'),
        "partner_phone": request.data.get('phone'),
        "partner_mobile": request.data.get('mobile'),
        "date_of_birth": request.data.get('date_of_birth'),
        "qualification": request.data.get('qualification'),
        "location": request.data.get('location'),
        "experience": request.data.get('experience'),
        "preferred_job_location": request.data.get('preferred_job_location'),
        "key_skills": request.data.get('key_skills'),
        "notice_period": request.data.get('notice_period'),
        "current_company": request.data.get('current_company'),
        "current_designation": request.data.get('current_designation'),
        "current_monthly_gross_salary": request.data.get('current_monthly_gross_salary'),
        "relevant_experience": request.data.get('relevant_experience'),
    }

    fields = {k: v for k, v in fields.items() if v not in ['', None]}

    if not fields:
        return Response({
            "status": False,
            "message": "No fields provided for update"
        }, status=400)

    try:

        with connection.cursor() as cursor:

            check_query = """
                SELECT id
                FROM hr_applicant
                WHERE id = %s
            """
            cursor.execute(check_query, [applicant_id])

            if not cursor.fetchone():
                return Response({
                    "status": False,
                    "message": "Applicant not found"
                }, status=404)

            set_clause = ", ".join([f"{key} = %s" for key in fields.keys()])

            values = list(fields.values())
            values.append(applicant_id)

            update_query = f"""
                UPDATE hr_applicant
                SET {set_clause}
                WHERE id = %s
            """

            cursor.execute(update_query, values)

            return Response({
                "status": True,
                "message": "Applicant updated successfully",
                "applicant_id": applicant_id
            })

    except Exception as e:
        return Response({
            "status": False,
            "message": str(e)
        }, status=400)




# ============================================================
# JOB SOURCING AUTOMATION — APNA PLATFORM
# ============================================================

import requests
import json
import hashlib
from datetime import datetime
from django.http import JsonResponse
from django.views import View
from django.utils.decorators import method_decorator
from django.views.decorators.csrf import csrf_exempt
from django.core.cache import cache
import logging
from urllib.parse import quote

logger = logging.getLogger(__name__)



# Get free key at: https://console.groq.com  (no credit card)
GROQ_API_KEY = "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"
GROQ_URL = "https://api.groq.com/openai/v1/chat/completions"




CACHE_TTL = 60 * 60 * 6

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-IN,en;q=0.9",
    "Accept-Encoding": "gzip, deflate, br",
    "Connection": "keep-alive",
}


# ── Strategy 1: Apna GraphQL API (discovered from their web app) ─────────────




# ── Strategy 2: Scrape Apna search page HTML → send to Gemini ────────────────

def _fetch_via_scrape_gemini(keyword, city, page):
    """Scrape Apna search results page and extract jobs using Groq."""
    try:
        search_url = (
            f"https://apna.co/jobs?q={quote(keyword)}"
            f"&city={quote(city)}&page={page}"
        )
        logger.info("Scraping URL: %s", search_url)

        # Use a more realistic browser header to bypass blocking
        scrape_headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                          "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,"
                      "image/avif,image/webp,image/apng,*/*;q=0.8",
            "Accept-Language": "en-IN,en-GB;q=0.9,en-US;q=0.8,en;q=0.7",
            "Accept-Encoding": "gzip, deflate, br",
            "Connection": "keep-alive",
            "Upgrade-Insecure-Requests": "1",
            "Sec-Fetch-Dest": "document",
            "Sec-Fetch-Mode": "navigate",
            "Sec-Fetch-Site": "none",
            "Sec-Fetch-User": "?1",
            "Cache-Control": "max-age=0",
        }

        resp = requests.get(search_url, headers=scrape_headers, timeout=20)
        logger.info("Apna scrape status: %s", resp.status_code)
        logger.info("Apna HTML length: %s chars", len(resp.text))
        logger.info("Apna HTML preview: %s", resp.text[:500])

        if resp.status_code != 200:
            logger.warning("Apna page scrape returned %s", resp.status_code)
            return []

        html = resp.text

        # Log what markers we find
        logger.info("job-card found at: %s", html.find("job-card"))
        logger.info("jobTitle found at: %s", html.find("jobTitle"))
        logger.info("__NEXT_DATA__ found at: %s", html.find("__NEXT_DATA__"))

        # Try to extract Next.js JSON data (most reliable)
        next_data_start = html.find("__NEXT_DATA__")
        if next_data_start != -1:
            json_start = html.find("{", next_data_start)
            json_end = html.find("</script>", next_data_start)
            if json_start != -1 and json_end != -1:
                next_json_str = html[json_start:json_end]
                logger.info("Found __NEXT_DATA__, length: %s", len(next_json_str))
                try:
                    next_data = json.loads(next_json_str)

                    # Dig into Next.js page props to find job list
                    props = next_data.get("props", {})
                    page_props = props.get("pageProps", {})

                    logger.info("pageProps keys: %s", list(page_props.keys()))

                    # Try common keys where Apna stores job listings
                    job_list = (
                        page_props.get("jobs")
                        or page_props.get("jobList")
                        or page_props.get("jobListings")
                        or page_props.get("data", {}).get("jobs")
                        or page_props.get("initialData", {}).get("jobs")
                        or page_props.get("searchResults", {}).get("jobs")
                        or page_props.get("results")
                        or []
                    )

                    logger.info("Job list found, count: %s", len(job_list))

                    if job_list and isinstance(job_list, list):
                        logger.info("Sample job keys: %s", list(job_list[0].keys()) if job_list else [])
                        logger.info("Sample job data: %s", json.dumps(job_list[0], indent=2))
                        return [_map_job(j) for j in job_list if isinstance(j, dict)]

                    # If no direct key found, send pageProps as text to Groq
                    page_props_str = json.dumps(page_props)
                    logger.info("Sending pageProps to Groq, length: %s", len(page_props_str))
                    return _extract_jobs_via_llm(page_props_str[:8000], keyword=keyword, city=city)

                except json.JSONDecodeError as e:
                    logger.warning("Failed to parse __NEXT_DATA__ JSON: %s", e)

        # Fallback: find job card section
        start = html.find("job-card")
        if start == -1:
            start = html.find("jobTitle")
        if start == -1:
            start = 0

        snippet = html[max(0, start - 200): start + 15000]
        logger.info("Snippet length sent to Groq: %s", len(snippet))

        return _extract_jobs_via_llm(snippet, keyword=keyword, city=city)

    except Exception as e:
        logger.warning("Scrape strategy failed: %s", e)
    return []


# ── Strategy 3: Apna REST API with alternate known endpoints ─────────────────

def _fetch_via_rest(keyword, city, page):
    """Try known alternate REST endpoints."""
    endpoints = [
        {
            "url": "https://apna.co/api/v3/jobs/search",
            "method": "GET",
            "params": {"q": keyword, "city": city, "page": page, "size": 20, "sort": "date"},
        },
        {
            "url": "https://apna.co/api/v1/job/search",
            "method": "POST",
            "json": {"keyword": keyword, "city": city, "page": page, "limit": 20},
        },
        {
            "url": f"https://apna.co/api/v2/job/list?keyword={quote(keyword)}&city={quote(city)}&page={page}",
            "method": "GET",
            "params": {},
        },
    ]

    for ep in endpoints:
        try:
            method = ep.get("method", "GET")
            if method == "GET":
                resp = requests.get(
                    ep["url"],
                    headers={**HEADERS, "Accept": "application/json"},
                    params=ep.get("params", {}),
                    timeout=12,
                )
            else:
                resp = requests.post(
                    ep["url"],
                    headers={**HEADERS, "Content-Type": "application/json"},
                    json=ep.get("json", {}),
                    timeout=12,
                )

            if resp.status_code == 200 and resp.text.strip():
                try:
                    data = resp.json()
                    jobs = _normalize_jobs_direct(data)
                    if jobs:
                        logger.info("REST endpoint worked: %s", ep["url"])
                        return jobs
                except Exception:
                    pass
        except Exception as e:
            logger.warning("REST endpoint %s failed: %s", ep.get("url"), e)

    return []


# ── Normalizers ───────────────────────────────────────────────

def _map_job(item):
    """Map a raw Apna job dict to our standard schema."""
    # Apna wraps each job as {"type": 3, "data": {...}}
    if "data" in item and isinstance(item["data"], dict):
        item = item["data"]

    job_id = item.get("id") or ""

    # company is under "organization" key
    org = item.get("organization") or {}
    company = org.get("name") or ""

    # location is under "address" -> "city" -> "name"
    address = item.get("address") or {}
    city_obj = address.get("city") or {}
    city_name = item.get("location_name") or ""
    area = address.get("area") or ""
    location = f"{area}, {city_name}".strip(", ") if area else city_name

    # salary fields are flat
    salary_min = item.get("min_salary") or item.get("fixed_min_salary") or 0
    salary_max = item.get("max_salary") or item.get("fixed_max_salary") or 0

    # experience
    experience = item.get("experience_in_years") or ""

    # skills — not present in this response, use category as fallback
    skills_raw = item.get("skills") or item.get("tags") or item.get("keySkills") or []
    if isinstance(skills_raw, str):
        skills = [s.strip() for s in skills_raw.split(",") if s.strip()]
    elif isinstance(skills_raw, list):
        skills = skills_raw
    else:
        skills = []

    # posted date
    posted_on = item.get("created_on") or item.get("last_updated") or ""

    # job URL — use public_url directly
    job_url = item.get("public_url") or item.get("public_url_v2") or f"https://apna.co/job/{job_id}"

    return {
        "job_id":     str(job_id),
        "title":      item.get("title") or item.get("type") or "",
        "company":    company,
        "location":   location,
        "salary_min": salary_min,
        "salary_max": salary_max,
        "experience": experience,
        "skills":     skills,
        "posted_on":  posted_on,
        "job_url":    job_url,
        "source":     "apna",
    }

def _normalize_jobs_direct(raw):
    """Try to extract jobs from any known JSON structure."""
    items = (
        raw.get("data", {}).get("jobs") if isinstance(raw.get("data"), dict) else None
        or raw.get("data", {}).get("results") if isinstance(raw.get("data"), dict) else None
        or raw.get("jobs")
        or raw.get("results")
        or raw.get("data")
        or []
    )
    if not isinstance(items, list):
        return []
    return [_map_job(i) for i in items if isinstance(i, dict)]


# ── Replace your entire _normalize_via_gemini function with this ─────────────

# add this import at the top if not already there
import re


def _clean_html_to_text(html):
    """Strip HTML tags and compress whitespace to reduce payload size."""
    # Remove script and style blocks entirely
    html = re.sub(r'<script[^>]*>.*?</script>', '', html, flags=re.DOTALL)
    html = re.sub(r'<style[^>]*>.*?</style>', '', html, flags=re.DOTALL)
    # Remove all HTML tags
    text = re.sub(r'<[^>]+>', ' ', html)
    # Collapse whitespace
    text = re.sub(r'\s+', ' ', text).strip()
    return text


def _build_prompt(content, keyword, city):
    return f"""Extract job postings from this Apna platform text for "{keyword}" in "{city}".
Return ONLY a valid JSON array. No markdown. No explanation.

Each object must have exactly:
job_id, title, company, location, salary_min, salary_max, experience, skills, posted_on, job_url, source.

Rules: "" for missing strings, 0 for missing numbers, [] for missing arrays, source always "apna".

TEXT:
{content[:4000]}
"""


def _parse_llm_response(text):
    cleaned = text.strip()
    if "```" in cleaned:
        parts = cleaned.split("```")
        for part in parts:
            if part.startswith("json"):
                cleaned = part[4:].strip()
                break
            elif part.strip().startswith("["):
                cleaned = part.strip()
                break
    return json.loads(cleaned)


def _extract_via_groq(content, keyword="", city=""):
    if not GROQ_API_KEY or GROQ_API_KEY == "YOUR_GROQ_API_KEY_HERE":
        logger.warning("Groq key not set.")
        return []
    try:
        prompt = _build_prompt(content, keyword, city)
        logger.info("Groq prompt length: %s chars", len(prompt))

        resp = requests.post(
            GROQ_URL,
            headers={
                "Authorization": f"Bearer {GROQ_API_KEY}",
                "Content-Type": "application/json",
            },
            json={
                "model": "openai/gpt-oss-120b",
                "messages": [{"role": "user", "content": prompt}],
                "temperature": 0,
                "max_tokens": 4096,
            },
            timeout=30,
        )
        logger.info("Groq response status: %s", resp.status_code)
        logger.info("Groq response body: %s", resp.text[:500])

        if resp.status_code == 200:
            text = resp.json()["choices"][0]["message"]["content"]
            logger.info("Groq raw reply: %s", text[:300])
            jobs = _parse_llm_response(text)
            logger.info("Groq parsed jobs count: %s", len(jobs))
            return jobs
        else:
            logger.warning("Groq error: %s — %s", resp.status_code, resp.text[:300])
    except Exception as e:
        logger.error("Groq extraction failed: %s", e, exc_info=True)
    return []






def _extract_jobs_via_llm(content, keyword="", city=""):
    """Clean HTML first, then extract via Groq only."""
    clean_text = _clean_html_to_text(content)

    jobs = _extract_via_groq(clean_text, keyword, city)
    if jobs:
        logger.info("LLM extraction succeeded via Groq.")
        return jobs

    logger.error("Groq extraction failed or returned no jobs.")
    return []

# ── Main orchestrator ─────────────────────────────────────────

def _get_jobs(keyword, city, page):
    cache_key = f"apna_jobs_{hashlib.md5(f'{keyword}{city}{page}'.encode()).hexdigest()}"
    cached = cache.get(cache_key)
    if cached:
        logger.info("Returning cached jobs.")
        return cached

    # Strategy 1: Try REST endpoints
    jobs = _fetch_via_rest(keyword, city, page)

    # Strategy 2: Fallback — scrape page + Gemini extraction
    if not jobs:
        logger.info("REST failed, trying scrape + Gemini.")
        jobs = _fetch_via_scrape_gemini(keyword, city, page)

    if jobs:
        cache.set(cache_key, jobs, CACHE_TTL)

    return jobs


# ── View ──────────────────────────────────────────────────────

@method_decorator(csrf_exempt, name="dispatch")
class FetchApnaJobsView(View):
    """
    GET  /api/jobs/apna/?keyword=python+developer&city=Bangalore&page=1
    POST /api/jobs/apna/
    """

    def get(self, request):
        keyword = request.GET.get("keyword", "").strip()
        city = request.GET.get("city", "").strip()
        page = int(request.GET.get("page", 1))

        return self._respond(keyword, city, page)

    def post(self, request):
        try:
            body = json.loads(request.body or "{}")
        except json.JSONDecodeError:
            return JsonResponse(
                {"error": "Invalid JSON body."},
                status=400
            )

        keyword = body.get("keyword", "").strip()
        city = body.get("city", "").strip()
        page = int(body.get("page", 1))

        return self._respond(keyword, city, page)

    def _respond(self, keyword, city, page):
        try:
            jobs = _get_jobs(keyword, city, page)

            if not jobs:
                return JsonResponse({
                    "status": "no_results",
                    "message": "No jobs found.",
                    "keyword": keyword,
                    "city": city,
                    "page": page,
                    "jobs": [],
                }, status=200)

            # If no filters supplied, return all jobs from requested page
            if not keyword and not city:
                filtered_jobs = jobs

            else:
                filtered_jobs = []

                keyword_words = keyword.lower().split() if keyword else []
                city_words = city.lower().split() if city else []

                for job in jobs:

                    if not isinstance(job, dict):
                        continue

                    title = str(job.get("title", "")).lower()

                    location = str(
                        job.get("location")
                        or job.get("job_location")
                        or ""
                    ).lower()

                    title_match = (
                        all(word in title for word in keyword_words)
                        if keyword_words else True
                    )

                    location_match = (
                        any(word in location for word in city_words)
                        if city_words else True
                    )

                    if title_match and location_match:
                        filtered_jobs.append(job)

            return JsonResponse({
                "status": "success",
                "source": "apna",
                "keyword": keyword,
                "city": city,
                "page": page,
                "count": len(filtered_jobs),
                "fetched_at": datetime.utcnow().isoformat() + "Z",
                "jobs": filtered_jobs,
            })

        except Exception as e:
            return JsonResponse({
                "status": "error",
                "message": str(e)
            }, status=500)

import uuid
from .models import LiveSession,LiveSessionJobs
from .serializers import LiveSessionSerializer

@api_view(['POST'])
def generate_guest_token(request):

    url = "https://2j1g168nf8.execute-api.us-east-1.amazonaws.com/dev/guest"

    payload = {
        "subject": "ExternalGuestIdentifier",
        "displayName": "Job Seeker"
    }

    response = requests.post(
        url,
        json=payload
    )

    return Response(response.json())


@api_view(['GET'])
def live_users(request):

    sessions = LiveSession.objects.filter(status="live")

    data = LiveSessionSerializer(sessions, many=True).data

    return Response(data)


@api_view(['POST'])
def start_live(request):

    user_id = request.data.get("user_id")
    applicant_id = request.data.get("applicant_id",'')
    job_id = request.data.get("job_id",'')
    room_name = request.data.get("room_name",'')

    try:
        if not job_id:
            existing_session = LiveSession.objects.filter(
                user_id=user_id,
                applicant_id=applicant_id,
            ).first()

            if existing_session:
                existing_session.status = "live"
                existing_session.room_name = room_name
                existing_session.save()
                return Response({
                    "message": "started live"
                })
            session = LiveSession.objects.create(user_id=user_id,
                applicant_id=applicant_id,
                status="live"
            )

            return Response({
                "message": "started live"
            })
        else:
            existing_session = LiveSessionJobs.objects.filter(
                livesession__user_id=user_id,
                livesession__applicant_id=applicant_id,
                job_id=job_id
            ).first()

            if existing_session:
                existing_session.status = "live"
                existing_session.room_name = room_name
                existing_session.save()
                return Response({
                    "message": "started live"
                })
            session = LiveSession.objects.filter(
                user_id=user_id,
                applicant_id=applicant_id,
            ).first()
            print(session,'session data')
            session = LiveSessionJobs.objects.create(job_id=job_id,
                room_name=room_name,livesession_id=session.id
            )

            return Response({
                "message": "started live"
            })
    except Exception as e:
        return Response({
            "message": str(e)
        })


@api_view(['POST'])
def stop_live(request):
    applicant_id = request.data.get("applicant_id")
    user_id = request.data.get("user_id")

    session_job = LiveSession.objects.filter(
        applicant_id=applicant_id,
        user_id=user_id
    ).first()

    if session_job:
        session_job.status = "offline"
        session_job.save(update_fields=["status"])

    return Response({
        "message": "Stopped live"
    })

@api_view(['POST'])
def uploadOrDeleteResume(request):
    try:
        applicant_id = request.data.get('applicant_id')
        delete_attachment_id = request.data.get('delete_attachment_id')
        uploaded_file = request.FILES.get('resume')

        uploaded_attachment_id = None

        with connection.cursor() as cursor:

            if delete_attachment_id:
                cursor.execute(
                    "SELECT id FROM ir_attachment WHERE id = %s",
                    [delete_attachment_id]
                )
                if not cursor.fetchone():
                    return JsonResponse({
                        "status": "error",
                        "message": f"Attachment with id {delete_attachment_id} not found."
                    }, status=404)

                cursor.execute(
                    "DELETE FROM ir_attachment WHERE id = %s",
                    [delete_attachment_id]
                )
                connection.commit()

            if uploaded_file and applicant_id:
                applicant_id = int(applicant_id)
                file_data = uploaded_file.read()
                encoded_data = base64.b64encode(file_data).decode('ascii')

                cursor.execute("""
                    INSERT INTO ir_attachment
                    (
                        name,
                        datas_fname,
                        res_model,
                        res_id,
                        type,
                        mimetype,
                        db_datas,
                        create_date,
                        write_date
                    )
                    VALUES (%s, %s, %s, %s, 'binary', %s, %s, NOW(), NOW())
                    RETURNING id
                """, [
                    uploaded_file.name,
                    uploaded_file.name,
                    'hr.applicant',
                    applicant_id,
                    uploaded_file.content_type or 'application/octet-stream',
                    encoded_data
                ])

                uploaded_attachment_id = cursor.fetchone()[0]
                connection.commit()

            elif uploaded_file and not applicant_id:
                return JsonResponse({
                    "status": "error",
                    "message": "applicant_id is required to upload a resume."
                }, status=400)

        return JsonResponse({
            "status": "success",
            "uploaded_attachment_id": uploaded_attachment_id,
            "deleted_attachment_id": delete_attachment_id
        })

    except ValueError:
        return JsonResponse({
            "status": "error",
            "message": "applicant_id must be a valid integer."
        }, status=400)

    except Exception as e:
        return JsonResponse({
            "status": "error",
            "message": str(e)
        }, status=500)
    


@api_view(['GET'])
def getApplicationsByEmployer(request):
    employer_id = request.GET.get('Employer_id', '')
    stage_id = request.GET.get('stage_id', '')
    job_id = request.GET.get('job_id', '')

    with connection.cursor() as cursor:
        query = """
            SELECT
                ia.id as attachment_id,
                ia.name as attachment_name,
                ia.mimetype,

                ha.name as applicant_name,
                ha.email_from,
                ha.partner_phone,
                ha.partner_mobile,
                ha.qualification,
                ha.address,
                ha.id as applicant_id,

                s.name as stage_name,
                s.id as stage_id,

                hj.name as applied_job_name,
                hj.id as applied_job_id,
                hj.user_id as employer_id,

                hr.id AS role_id,
                hr.name AS role_name,jf.name as job_fair_name,
                jf.id as job_fair_id,jf.date_start,jf.date_end,history.reason,aj.match_score,aj.match_resp,ru.id as user_id

            FROM hr_applicant ha

            LEFT JOIN ir_attachment ia
                ON ia.res_id = ha.id
                AND ia.res_model = 'hr.applicant'
                AND ia.name NOT ILIKE %s

            LEFT JOIN applied_jobs aj
                ON aj.applicant_id = ha.id

            LEFT JOIN hr_recruitment_stage s
                ON s.id = aj.stage_id

            LEFT JOIN hr_job hj
                ON hj.id = aj.job_id

            LEFT JOIN hr_role hr
                ON hr.id = hj.job_role_id
                
            LEFT JOIN job_fair jf ON jf.id = hj.job_fair_id and jf.mode='online' AND NOW() BETWEEN jf.date_start AND jf.date_end
            left join hr_applicant_status_history history on history.applied_job_id = aj.id and history.stage_id=aj.stage_id
            LEFT JOIN res_partner rp ON rp.id = ha.partner_id
            LEFT JOIN res_users ru ON ru.partner_id = rp.id
        """

        params = ['%masked%']
        conditions = []

        # Employer filter
        if employer_id:
            conditions.append("(hj.create_uid = %s OR hj.hr_responsible_id = %s)")
            params.extend([employer_id, employer_id])

        # Stage filter
        if stage_id:
            conditions.append("aj.stage_id = %s")
            params.append(stage_id)

        # Job filter
        if job_id:
            conditions.append("aj.job_id = %s")
            params.append(job_id)

        if conditions:
            query += " WHERE " + " AND ".join(conditions)

        query += " ORDER BY ha.id DESC"

        cursor.execute(query, params)
        rows = cursor.fetchall()

        applicant_map = {}

        for r in rows:
            applicant_id = r[9]
            match_percentage = ''
            score_details = ''
            if not r[22] and r[23] is None:
                try:
                    result = calculate_resume_job_score(applicant_id=applicant_id,job_id=job_id)
                    score_details = result["score_details"] if result["score_details"] else None
                    match_percentage = score_details["match_percentage"] if score_details else None
                    cursor.execute("""UPDATE applied_jobs SET match_resp = %s,
                        match_score = %s WHERE applicant_id = %s AND job_id = %s """, [
                        str(score_details),match_percentage,applicant_id,job_id])
                except Exception as e:
                    print(e)

            if applicant_id not in applicant_map:

                query2 = """
                    SELECT
                        A.id as shortlisted_id,
                        A.shortlisted_datetime,
                        C.name as shortlisted_by
                    FROM shortlisted_details A
                    LEFT JOIN res_users B
                        ON B.id = A.shortlisted_by
                    LEFT JOIN res_partner C
                        ON C.id = B.partner_id
                    WHERE A.applicant_id = %s
                """

                cursor.execute(query2, [applicant_id])
                columns = [col[0] for col in cursor.description]
                rows2 = cursor.fetchall()

                shortlisted_data = [
                    dict(zip(columns, row)) for row in rows2
                ]
                live_data = None
                try:
                    # Live status: same logic as getAllResumes
                    cursor.execute("""select B.room_name,B.scheduled_at,B.interview_type from register_LiveSession A 
                            left join register_LiveSessionJobs B on A.id=B.livesession_id and B.job_id=%s 
                            where A.applicant_id=%s and A.status='live' LIMIT 1""",
                        [r[13],applicant_id])
                    live_data = cursor.fetchone()
                except Exception as e:
                    print(e)
                is_live = bool(live_data)
                room_name = live_data[0] if live_data else False
                interview_type = live_data[2] if live_data else False
                cursor.execute("""select ce.id as event_id,ce.start,ce.stop,ce.name AS interview_title,ce.preferred_datetime_status,
                        ce.write_uid from calendar_event ce 
                        left JOIN calendar_event_res_partner_rel cp_rel ON cp_rel.calendar_event_id = ce.id
                        left JOIN res_partner rp ON cp_rel.res_partner_id = rp.id
                        left JOIN hr_applicant ha ON ha.partner_id = rp.id
                        left JOIN hr_job hj ON hj.id = ce.job_post_id
                        where ha.id=%s and hj.id=%s
                """,[applicant_id,r[13]])
                event = cursor.fetchone()
                applicant_map[applicant_id] = {
                    "attachments": [],
                    "applicant_name": r[3],
                    "email": r[4],
                    "phone": r[5],
                    "mobile": r[6],
                    "qualification": r[7],
                    "address": r[8],
                    "applicant_id": applicant_id,
                    "event_id":event[0] if event else '',
                    "event_start":event[1]+ timedelta(hours=5, minutes=30) if event else '',
                    "event_stop":event[2]+ timedelta(hours=5, minutes=30) if event else '',
                    "event_title":event[3] if event else '',
                    "preferred_datetime_status":event[4] if event else '',
                    "event_updated_by":event[5] if event else '',
                    "stage_name": r[10],
                    "stage_id": r[11],

                    "applied_job_name": r[12],
                    "applied_job_id": r[13],

                    "employer_id": r[14],

                    "role_id": r[15],
                    "role_name": r[16],
                    "job_fair_name": r[17],
                    "job_fair_id": r[18],
                    "date_start": r[19],
                    "date_end": r[20],
                    "reason":r[21],
                    "match_score":r[22] or match_percentage or 0,
                    "user_id":r[24],

                    "shortlisted_details": shortlisted_data,
                    "shortlisted_data": shortlisted_data,
                    "live": is_live,
                    "room_name": room_name,
                    "interview_type": interview_type,
                }

            if r[0]:
                applicant_map[applicant_id]["attachments"].append({
                    "attachment_id": r[0],
                    "file_name": r[1],
                    "mimetype": r[2],
                    "url": f'{django_url}/view/resume?attachment_id={r[0]}',
                })

        resumes = list(applicant_map.values())

        if not resumes:
            return Response({
                "status": False,
                "message": "No applications found",
                "data": []
            })

        return Response({
            "status": True,
            "message": "Applications fetched successfully",
            "data": resumes
        })



#==================================================================================#
#=================GetParticipatingEmployersByJobFairID=============================#
#==================================================================================#


from django.http import JsonResponse
from django.db import connection
from django.views import View

class GetParticipatingEmployersByJobFairID(View):
    
    def get(self, request):
        job_fair_id = request.GET.get('job_fair_id')

        # Validate input
        if not job_fair_id:
            return JsonResponse({
                'status': 'error',
                'message': 'job_fair_id is required'
            }, status=400)

        try:
            job_fair_id = int(job_fair_id)
        except ValueError:
            return JsonResponse({
                'status': 'error',
                'message': 'job_fair_id must be a valid integer'
            }, status=400)

        try:
            with connection.cursor() as cursor:

                # Step 1: Check if job fair exists
                cursor.execute("""
                    SELECT id, name 
                    FROM job_fair 
                    WHERE id = %s
                """, [job_fair_id])

                job_fair = cursor.fetchone()

                if not job_fair:
                    return JsonResponse({
                        'status': 'error',
                        'message': f'No Job Fair found with id {job_fair_id}'
                    }, status=404)

                job_fair_db_id = job_fair[0]
                job_fair_name  = job_fair[1]

                # Step 2: Get distinct companies from hr_job linked to this job fair
                cursor.execute("""
                    SELECT DISTINCT
                        rc.id         AS company_id,
                        rc.name       AS company_name,
                        rc.email      AS company_email,
                        rc.phone      AS company_phone
                    FROM hr_job hj
                    INNER JOIN res_company rc ON rc.id = hj.company_id
                    WHERE hj.job_fair_id = %s
                    AND hj.company_id IS NOT NULL
                    ORDER BY rc.name ASC
                """, [job_fair_db_id])

                columns = ['company_id', 'company_name', 'company_email', 'company_phone']
                employers = [
                    dict(zip(columns, row))
                    for row in cursor.fetchall()
                ]

            return JsonResponse({
                'status': 'success',
                'job_fair_id': job_fair_db_id,
                'job_fair_name': job_fair_name,
                'total_employers': len(employers),
                'employers': employers
            }, status=200)

        except Exception as e:
            return JsonResponse({
                'status': 'error',
                'message': str(e)
            }, status=500)





#=========================================================================#
#=================getJobPostDetalsByJobFairID=============================#
#=========================================================================#

from rest_framework.decorators import api_view
from rest_framework.response import Response
from rest_framework import status
from django.db import connection

@api_view(["GET"])
def getJobPostDetailsByJobFairID(request):

    job_fair_id = request.GET.get('job_fair_id')

    # Validate input
    if not job_fair_id:
        return Response({
            'status': 'error',
            'message': 'job_fair_id is required'
        }, status=status.HTTP_400_BAD_REQUEST)

    try:
        job_fair_id = int(job_fair_id)
    except ValueError:
        return Response({
            'status': 'error',
            'message': 'job_fair_id must be a valid integer'
        }, status=status.HTTP_400_BAD_REQUEST)

    try:
        with connection.cursor() as cursor:

            # Step 1: Check if job fair exists
            cursor.execute("""
                SELECT id, name
                FROM job_fair
                WHERE id = %s
            """, [job_fair_id])

            job_fair = cursor.fetchone()

            if not job_fair:
                return Response({
                    'status': 'error',
                    'message': f'No Job Fair found with id {job_fair_id}'
                }, status=status.HTTP_404_NOT_FOUND)

            job_fair_db_id = job_fair[0]
            job_fair_name  = job_fair[1]

            # Step 2: Get job post details from hr_job linked to this job fair
            cursor.execute("""
                SELECT
                    hj.id                   AS job_post_id,
                    hj.name                 AS job_title,
                    hj.job_type             AS job_type,
                    hj.work_location        AS work_location,
                    hj.salary               AS salary,
                    hj.no_of_recruitment    AS no_of_vacancies,
                    hj.experience_required  AS experience_required
                FROM hr_job hj
                WHERE hj.job_fair_id = %s
                ORDER BY hj.id ASC
            """, [job_fair_db_id])

            columns = [
                'job_post_id',
                'job_title',
                'job_type',
                'work_location',
                'salary',
                'no_of_vacancies',
                'experience_required'
            ]

            job_posts = [
                dict(zip(columns, row))
                for row in cursor.fetchall()
            ]

        return Response({
            'status': 'success',
            'job_fair_id': job_fair_db_id,
            'job_fair_name': job_fair_name,
            'total_job_posts': len(job_posts),
            'job_posts': job_posts
        }, status=status.HTTP_200_OK)

    except Exception as e:
        return Response({
            'status': 'error',
            'message': str(e)
        }, status=status.HTTP_500_INTERNAL_SERVER_ERROR)




#=========================================================================#
#=========================getJobFairList==================================#
#=========================================================================#

@api_view(["GET"])
def getJobFairList(request):

    try:
        with connection.cursor() as cursor:

            cursor.execute("""
                SELECT
                    id,
                    name,
                    date_start,
                    date_end,
                    mode,
                    operating_hours,
                    location_focus,
                    status
                FROM job_fair
                WHERE status IN ('upcoming', 'in_progress')
                ORDER BY date_start DESC;
            """)

            columns = [col[0] for col in cursor.description]
            rows = cursor.fetchall()
            
            job_fairs = []
            for row in rows:
                record = dict(zip(columns, row))
                
                # Transform status as per requirements
                raw_status = record.get('status')
                if raw_status == 'upcoming':
                    display_status = "Upcoming"
                elif raw_status == 'in_progress':
                    display_status = "In Progress"
                else:
                    display_status = raw_status

                job_fairs.append({
                    "job_fair_id": record.get("id"),
                    "job_fair_name": record.get("name"),
                    "job_fair_status": display_status,
                    "start_date": str(record.get("date_start")) if record.get("date_start") else None,
                    "end_date": str(record.get("date_end")) if record.get("date_end") else None,
                    "mode": record.get("mode"),
                    "operating_hours": record.get("operating_hours"),
                    "location": record.get("location_focus")
                })

        if not job_fairs:
            return Response({
                'status': 'success',
                'message': 'No Job Fairs found',
                'total_job_fairs': 0,
                'job_fairs': []
            }, status=status.HTTP_200_OK)

        return Response({
            'status': 'success',
            'total_job_fairs': len(job_fairs),
            'job_fairs': job_fairs
        }, status=status.HTTP_200_OK)

    except Exception as e:
        return Response({
            'status': 'error',
            'message': str(e)
        }, status=status.HTTP_500_INTERNAL_SERVER_ERROR)




#==================================================================================#
#=================getJobFairDetailsByID===========================================#
#==================================================================================#

@api_view(["GET"])
def getJobFairDetailsByID(request):

    job_fair_id = request.GET.get('job_fair_id')

    # Validate input
    if not job_fair_id:
        return Response({
            'status': 'error',
            'message': 'job_fair_id is required'
        }, status=status.HTTP_400_BAD_REQUEST)

    try:
        job_fair_id = int(job_fair_id)
    except ValueError:
        return Response({
            'status': 'error',
            'message': 'job_fair_id must be a valid integer'
        }, status=status.HTTP_400_BAD_REQUEST)

    try:
        with connection.cursor() as cursor:

            # Step 1: Check if job fair exists
            cursor.execute("""
                SELECT id, name
                FROM job_fair
                WHERE id = %s
            """, [job_fair_id])

            job_fair = cursor.fetchone()

            if not job_fair:
                return Response({
                    'status': 'error',
                    'message': f'No Job Fair found with id {job_fair_id}'
                }, status=status.HTTP_404_NOT_FOUND)

            job_fair_db_id = job_fair[0]
            job_fair_name  = job_fair[1]

            # Step 2: Get all job posts with their company details in one query
            cursor.execute("""
                SELECT
                    rc.id                   AS company_id,
                    rc.name                 AS company_name,
                    rc.email                AS company_email,
                    rc.phone                AS company_phone,
                    hj.id                   AS job_post_id,
                    hj.name                 AS job_title,
                    hj.job_type             AS job_type,
                    hj.work_location        AS work_location,
                    hj.salary               AS salary,
                    hj.no_of_recruitment    AS no_of_vacancies,
                    hj.experience_required  AS experience_required
                FROM hr_job hj
                INNER JOIN res_company rc ON rc.id = hj.company_id
                WHERE hj.job_fair_id = %s
                AND hj.company_id IS NOT NULL
                ORDER BY rc.name ASC, hj.id ASC
            """, [job_fair_db_id])

            rows = cursor.fetchall()

        # Step 3: Group job posts under their company
        employers_dict = {}

        for row in rows:
            company_id      = row[0]
            company_name    = row[1]
            company_email   = row[2]
            company_phone   = row[3]
            job_post_id     = row[4]
            job_title       = row[5]
            job_type        = row[6]
            work_location   = row[7]
            salary          = row[8]
            no_of_vacancies = row[9]
            experience_required = row[10]

            # If company not yet in dict, add it
            if company_id not in employers_dict:
                employers_dict[company_id] = {
                    'company_id':    company_id,
                    'company_name':  company_name,
                    'company_email': company_email,
                    'company_phone': company_phone,
                    'job_posts':     []
                }

            # Append job post under this company
            employers_dict[company_id]['job_posts'].append({
                'job_post_id':          job_post_id,
                'job_title':            job_title,
                'job_type':             job_type,
                'work_location':        work_location,
                'salary':               salary,
                'no_of_vacancies':      no_of_vacancies,
                'experience_required':  experience_required
            })

        # Step 4: Add total_job_posts count under each company
        employers_list = []
        for company in employers_dict.values():
            company['total_job_posts'] = len(company['job_posts'])
            employers_list.append(company)

        return Response({
            'status':        'success',
            'job_fair_id':   job_fair_db_id,
            'job_fair_name': job_fair_name,
            'total_employers': len(employers_list),
            'employers':     employers_list
        }, status=status.HTTP_200_OK)

    except Exception as e:
        return Response({
            'status': 'error',
            'message': str(e)
        }, status=status.HTTP_500_INTERNAL_SERVER_ERROR)





import asyncio
import base64
import io
import json

import edge_tts
import requests
from django.http import JsonResponse
from django.views.decorators.csrf import csrf_exempt
from django.views.decorators.http import require_http_methods


# ------------------------------------------------------------------
# Map language codes to edge-tts voice names
# Add / remove languages as needed
# ------------------------------------------------------------------
EDGE_TTS_VOICE_MAP = {
    "female": {
        "en":  "en-IN-NeerjaNeural",
        "ta":  "ta-IN-PallaviNeural",
        "hi":  "hi-IN-SwaraNeural",
        "te":  "te-IN-ShrutiNeural",
        "ml":  "ml-IN-SobhanaNeural",
        "kn":  "kn-IN-SapnaNeural",
        "mr":  "mr-IN-AarohiNeural",
        "bn":  "bn-IN-TanishaaNeural",
        "gu":  "gu-IN-DhwaniNeural",
        "pa":  "pa-IN-OjasveeNeural",
    },
    "male": {
        "en":  "en-IN-PrabhatNeural",
        "ta":  "ta-IN-ValluvarNeural",
        "hi":  "hi-IN-MadhurNeural",
        "te":  "te-IN-MohanNeural",
        "ml":  "ml-IN-MidhunNeural",
        "kn":  "kn-IN-GaganNeural",
        "mr":  "mr-IN-ManoharNeural",
        "bn":  "bn-IN-BashkarNeural",
        "gu":  "gu-IN-NiranjanNeural",
        "pa":  "pa-IN-OjasveeNeural",
    },
}



import speech_recognition as sr
import tempfile
import os
import os
import os
os.environ["PATH"] += os.pathsep + os.path.dirname(
    r"E:\ffmpeg-8.1.1-essentials_build\bin\ffmpeg.exe" # Update this path to where ffmpeg is located on your system according to dev
)

from pydub import AudioSegment

from django.conf import settings as django_settings

def _setup_ffmpeg():
    ffmpeg = getattr(django_settings, 'FFMPEG_PATH', '')
    ffprobe = getattr(django_settings, 'FFPROBE_PATH', '')
    if ffmpeg:
        AudioSegment.converter = ffmpeg
        AudioSegment.ffmpeg = ffmpeg
    if ffprobe:
        AudioSegment.ffprobe = ffprobe

_setup_ffmpeg()
# AudioSegment.converter = r"E:\ffmpeg-8.1.1-essentials_build\bin\ffmpeg.exe"
# AudioSegment.ffmpeg = r"E:\ffmpeg-8.1.1-essentials_build\bin\ffmpeg.exe"
# AudioSegment.ffprobe = r"E:\ffmpeg-8.1.1-essentials_build\bin\ffprobe.exe"

from deep_translator import GoogleTranslator
import threading
_tts_lock = threading.Lock()

def translate_text(text: str, source_lang: str, target_lang: str) -> str:
    import socket
    import time
    last_error = None
    for attempt in range(3):   # retry up to 3 times
        try:
            old_timeout = socket.getdefaulttimeout()
            socket.setdefaulttimeout(8)
            try:
                translated = GoogleTranslator(source=source_lang, target=target_lang).translate(text)
            finally:
                socket.setdefaulttimeout(old_timeout)
            return translated
        except Exception as e:
            last_error = e
            print(f"Translation attempt {attempt + 1} failed: {e}")
            if attempt < 2:
                time.sleep(1)   # wait 1 second before retry
    raise RuntimeError(f"Translation failed after 3 attempts: {str(last_error)}")


async def text_to_speech_bytes(text: str, lang_code: str, gender: str = "female") -> bytes:
    """
    Convert translated text to speech audio using edge-tts.
    Returns raw MP3 bytes.
    """
    gender_map = EDGE_TTS_VOICE_MAP.get(gender, EDGE_TTS_VOICE_MAP["female"])
    voice = gender_map.get(lang_code, "en-IN-NeerjaNeural")
    communicate = edge_tts.Communicate(text, voice)

    audio_buffer = io.BytesIO()
    async for chunk in communicate.stream():
        if chunk["type"] == "audio":
            audio_buffer.write(chunk["data"])

    audio_buffer.seek(0)
    return audio_buffer.read()


@csrf_exempt
@require_http_methods(["POST"])
def voice_translate(request):
    """
    Single endpoint for real-time voice translation.

    Expected JSON body:
    {
        "transcript":    "candidate's spoken text (from browser Web Speech API)",
        "source_lang":   "ta",   // detected/sent by browser Web Speech API
        "target_lang":   "en"    // selected by HR/recruiter on their UI
    }

    Response JSON:
    {
        "success":          true,
        "translated_text":  "...",
        "audio_base64":     "...",   // base64-encoded MP3 audio
        "source_lang":      "ta",
        "target_lang":      "en"
    }
    """
    try:
        # ── 1. Parse request body ──────────────────────────────────
        try:
            body = json.loads(request.body)
        except json.JSONDecodeError:
            return JsonResponse(
                {"success": False, "error": "Invalid JSON body."},
                status=400,
            )

        transcript  = body.get("transcript", "").strip()
        source_lang = body.get("source_lang", "").strip()
        target_lang = body.get("target_lang", "").strip()

        if not transcript:
            return JsonResponse(
                {"success": False, "error": "transcript is required."},
                status=400,
            )
        if not target_lang:
            return JsonResponse(
                {"success": False, "error": "target_lang is required."},
                status=400,
            )

        # Default source_lang to "auto" so LibreTranslate detects it
        if not source_lang:
            source_lang = "auto"

        # ── 2. Skip translation if same language ──────────────────
        if source_lang != "auto" and source_lang == target_lang:
            translated_text = transcript
        else:
            translated_text = translate_text(transcript, source_lang, target_lang)

        # ── 3. Convert translated text → speech (MP3) ─────────────
        gender = body.get("gender", "female").strip()
        try:
            loop = asyncio.get_event_loop()
            if loop.is_closed():
                loop = asyncio.new_event_loop()
                asyncio.set_event_loop(loop)
            audio_bytes = loop.run_until_complete(text_to_speech_bytes(translated_text, target_lang, gender))
        except RuntimeError:
            loop = asyncio.new_event_loop()
            asyncio.set_event_loop(loop)
            audio_bytes = loop.run_until_complete(text_to_speech_bytes(translated_text, target_lang, gender))

        # ── 4. Encode audio as base64 for JSON response ───────────
        audio_base64 = base64.b64encode(audio_bytes).decode("utf-8")

        return JsonResponse({
            "success":         True,
            "translated_text": translated_text,
            "audio_base64":    audio_base64,   # frontend plays this directly
            "source_lang":     source_lang,
            "target_lang":     target_lang,
        })

    except RuntimeError as e:
        return JsonResponse({"success": False, "error": str(e)}, status=502)
    except Exception as e:
        return JsonResponse(
            {"success": False, "error": f"Unexpected error: {str(e)}"},
            status=500,
        )


@csrf_exempt
@require_http_methods(["POST"])
def voice_translate_audio(request):
    """
    Accepts raw audio file from browser Web Audio API.
    Does STT → Translation → TTS and returns base64 audio.
    """
    try:
        target_lang = request.POST.get("target_lang", "en").strip()
        gender = request.POST.get("gender", "female").strip()
        audio_file = request.FILES.get("audio")
        print(f"Gender Received: {gender}")
        print(f"Target Lang Received: {target_lang}")

        if not audio_file:
            return JsonResponse({"success": False, "error": "No audio file received."}, status=400)

        if not target_lang:
            return JsonResponse({"success": False, "error": "target_lang is required."}, status=400)

        # Save audio to temp file


        tmp_webm_path = None
        tmp_wav_path = None
        try:
            with tempfile.NamedTemporaryFile(suffix=".webm", delete=False) as tmp:
                for chunk in audio_file.chunks():
                    tmp.write(chunk)
                tmp_webm_path = tmp.name

            # Convert webm to wav using pydub
            tmp_wav_path = tmp_webm_path.replace(".webm", ".wav")
            audio_segment = AudioSegment.from_file(
                tmp_webm_path,
                format="webm",
                parameters=["-analyzeduration", "10M", "-probesize", "10M"]
            )
            audio_segment = audio_segment.set_frame_rate(16000).set_channels(1)

            # Boost volume by 6dB to improve STT recognition
            audio_segment = audio_segment + 6

            # Normalize audio
            audio_segment = audio_segment.normalize()

            audio_segment.export(tmp_wav_path, format="wav")

        except Exception as e:
            return JsonResponse({"success": False, "error": f"Audio conversion failed: {str(e)}"}, status=500)
        finally:
            # Clean up webm only after conversion is done
            if tmp_webm_path and os.path.exists(tmp_webm_path):
                try:
                    os.unlink(tmp_webm_path)
                except:
                    pass

        # Guard: reject very short audio (likely noise burst, not speech)
        wav_size = os.path.getsize(tmp_wav_path)
        print(f"WAV file size: {wav_size} bytes")
        MIN_WAV_BYTES = 32000  # ~1 second at 16kHz mono 16-bit
        if wav_size < MIN_WAV_BYTES:
            return JsonResponse(
                {"success": False, "error": "Audio too short, skipped."},
                status=200
            )

        # STT using Google Speech Recognition (free)
        recognizer = sr.Recognizer()
        try:
            with sr.AudioFile(tmp_wav_path) as source:
                print(f"Audio duration: {source.DURATION} seconds")
                recognizer.energy_threshold = 50
                recognizer.dynamic_energy_threshold = True
                recognizer.dynamic_energy_adjustment_damping = 0.10
                recognizer.dynamic_energy_ratio = 1.2
                recognizer.pause_threshold = 0.5
                recognizer.non_speaking_duration = 0.3
                audio_data = recognizer.record(source)
                transcript = recognizer.recognize_google(
                    audio_data,
                    show_all=False,
                )
        except sr.UnknownValueError:
            return JsonResponse({"success": False, "error": "Could not understand audio."}, status=200)
        except sr.RequestError as e:
            return JsonResponse({"success": False, "error": f"STT failed: {str(e)}"}, status=502)
        finally:
            try:
                os.unlink(tmp_wav_path)
            except:
                pass

        
        # Translate — fallback to original transcript if Google times out
        try:
            translated_text = translate_text(transcript, "auto", target_lang)
        except RuntimeError as e:
            print(f"Translation timed out, using original: {e}")
            translated_text = transcript   # fallback: speak original text

        # TTS — serialize concurrent requests to avoid asyncio loop conflicts
        audio_base64 = None
        try:
            with _tts_lock:
                try:
                    loop = asyncio.get_event_loop()
                    if loop.is_closed():
                        loop = asyncio.new_event_loop()
                        asyncio.set_event_loop(loop)
                    audio_bytes = loop.run_until_complete(text_to_speech_bytes(translated_text, target_lang, gender))
                except RuntimeError:
                    loop = asyncio.new_event_loop()
                    asyncio.set_event_loop(loop)
                    audio_bytes = loop.run_until_complete(text_to_speech_bytes(translated_text, target_lang, gender))
            audio_base64 = base64.b64encode(audio_bytes).decode("utf-8")
        except Exception as tts_err:
            print(f"TTS failed: {tts_err}")
            # Return translated text without audio — frontend will show it as text only
            return JsonResponse({
                "success": True,
                "transcript": transcript,
                "translated_text": translated_text,
                "audio_base64": None,
                "target_lang": target_lang,
            })

        return JsonResponse({
            "success": True,
            "transcript": transcript,
            "translated_text": translated_text,
            "audio_base64": audio_base64,
            "target_lang": target_lang,
        })

    except Exception as e:
        return JsonResponse({"success": False, "error": f"Unexpected error: {str(e)}"}, status=500)


@api_view(['POST'])
def send_whatsapp_message_template(request):
    to = request.data.get('to')
    message = request.data.get('message')

    url = f"https://graph.facebook.com/v22.0/{PHONE_NUMBER_ID}/messages"

    headers = {
        "Authorization": f"Bearer {META_ACCESS_TOKEN}",
        "Content-Type": "application/json"
    }

    payload = {
        "messaging_product": "whatsapp",
        "to": to,
        "type": "template",
        "template": {
            "name": "jaspers_market_plain_text_v1",
            "language": {
                "code": "en_US"
            },
            # "components": [
                # {
                    # "type": "body",
                    # "parameters": [
                        # {
                            # "type": "text",
                            # "text": "test"
                        # }, { "type": "text", "text": "SUJITH" }, { "type": "text", "text": "May 27, 2026" }
                    # ]
                # }
            # ]
        }
    }
    print(payload)

    response = requests.post(
        url,
        headers=headers,
        data=json.dumps(payload)
    )
    data = response.json()
    print(data)

    return Response({
        'status': 'success','message': data
    }, status=status.HTTP_200_OK)


@api_view(['POST'])
def send_whatsapp_message_text(request):
    to = request.data.get('to')
    message = request.data.get('message')

    url = f"https://graph.facebook.com/v22.0/{PHONE_NUMBER_ID}/messages"

    headers = {
        "Authorization": f"Bearer {META_ACCESS_TOKEN}",
        "Content-Type": "application/json"
    }

    payload = {
        "messaging_product": "whatsapp",
        "to": to,
        "type": "text",
        "text": {
            "body": message
        }
    }
    print(payload)

    response = requests.post(
        url,
        headers=headers,
        data=json.dumps(payload)
    )
    data = response.json()
    print(data)

    return Response({
        'status': 'success','message': data
    }, status=status.HTTP_200_OK)

#
# @api_view(["POST"])
# def jitsi_heartbeat(request):
#     room_name = request.data.get("room_name")
#     applicant_id = request.data.get("applicant_id")
#
#     session = LiveSession.objects.filter(
#         room_name=room_name,
#         applicant_id=applicant_id,
#     ).last()
#
#     if session:
#         session.last_seen = now()
#         session.save()
#
#     return Response({"message": "heartbeat updated"})

@api_view(['POST'])
def updateMeetStatus(request):
    try:
        applicant_id = request.data.get("applicant_id")
        meet_status = request.data.get("meet_status")
        room_name = request.data.get("room_name")
        interview_type = request.data.get("interview_type",'')
        job_id = request.data.get("job_id")
        scheduled_at = request.data.get("scheduled_at",'')

        if not applicant_id:
            return JsonResponse({
                "success": False,
                "message": "applicant_id is required"
            }, status=400)
        if meet_status == 'started':
            existing = LiveSessionJobs.objects.filter(
                livesession__applicant_id=applicant_id,
                meet_status__in=['accepted', 'started']).exclude(job_id=job_id).exists()

            if existing:
                return Response({"success": False,
                    "message": "Another interview is already active"}, status=400)
        session = LiveSessionJobs.objects.filter(
            livesession__applicant_id=applicant_id,
            job_id=job_id,
        ).order_by('-id').first()
        print(session)
        print(not session or session == None)

        if not session or session == None:
            if meet_status == 'scheduled':
                session_job = LiveSession.objects.filter(applicant_id=applicant_id).first()
                print(session_job)
                if not session_job or session_job == None:
                    with connection.cursor() as cr:
                        cr.execute("""SELECT A.id FROM hr_applicant HA LEFT JOIN res_partner B ON HA.partner_id = B.id
                            LEFT JOIN res_users A ON A.partner_id = B.id WHERE HA.id = %s""", (applicant_id,))
                        result = cr.fetchone()
                        print(result)
                        if result and result[0] != None:
                            user_id = result[0]
                            session_job = LiveSession.objects.create(user_id=user_id,
                                applicant_id=applicant_id, status="offline")
                            print(session_job)
                        else:
                            return Response({"success": False,"message": "Unable to schedule the meeting.Selected applicant does not have a user ID!"}, status=400)
                session = LiveSessionJobs.objects.create(job_id=job_id,
                    room_name=room_name,livesession_id=session_job.id,meet_status='scheduled',scheduled_at=scheduled_at,
                                                         interview_type=interview_type or "manual",
                )
                return JsonResponse({ "success": True, "message": "Scheduled Successfully",
                    "data": {
                        "applicant_id": applicant_id,
                        "meet_status": meet_status,
                        "scheduled_at": scheduled_at
                    }}, status=200)
            return JsonResponse({
                "success": False,
                "message": "Session not found"
            }, status=200
            )

        session.meet_status = meet_status
        if interview_type:
            session.interview_type = interview_type
        if meet_status == 'scheduled':
            session.scheduled_at = scheduled_at
            session.alert_sent = 'f'
        else:
            session.alert_sent = 't'
        session.email_status = ''
        session.save()

        return JsonResponse({
            "success": True,
            "message": "Meet status updated successfully",
            "data": {
                "applicant_id": applicant_id,
                "meet_status": session.meet_status,
                "scheduled_at": scheduled_at
            }
        })

    except Exception as e:
        return JsonResponse({
            "success": False,
            "message": str(e)
        }, status=500)

def generate_time_slots(opening_hours):
    start_str, end_str = opening_hours.split(" to ")

    start = datetime.strptime(start_str.strip(), "%I:%M %p")
    end = datetime.strptime(end_str.strip(), "%I:%M %p")

    slots = []

    while start < end:
        next_hour = start + timedelta(hours=1)

        slots.append({
            "label": f"{start.strftime('%I:%M %p')} - {next_hour.strftime('%I:%M %p')}",
            "value": f"{start.strftime('%H')}-{next_hour.strftime('%H')}"
        })

        start = next_hour

    return slots


@api_view(['GET'])
def get_available_slots(request):
    job_post_id = request.GET.get('job_post_id')
    interview_date = request.GET.get('interview_date')
    applicant_id = request.GET.get('applicant_id','')

    if not job_post_id or not interview_date:
        return Response({
            "status": False,
            "message": "job_post_id and interview_date are required"
        })

    try:
        common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")
        uid = common.authenticate(odoo_db, odoo_username, odoo_password, {})
        print(uid)

        if not uid:
            return JsonResponse(
                {"status": "error", "message": "Odoo Authentication Failed"},
                status=500
            )

        models = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/object")

        job_record = models.execute_kw(odoo_db,uid,odoo_password,'hr.job','search_read',
            [[['id', '=', int(job_post_id)]]],
            {'fields': ['job_fair_id']})
        fair_rec = models.execute_kw(odoo_db,uid,odoo_password,'job.fair','search_read',
            [[['id', '=', int(job_record[0].get('job_fair_id')[0])]]],
            {'fields': ['operating_hours']})
        hours = fair_rec[0]['operating_hours']

        slots = generate_time_slots(opening_hours = hours) if hours else []

        time_slots = slots if slots != [] else [
            {"label": "09:00 AM - 10:00 AM", "value": "09-10"},
            {"label": "10:00 AM - 11:00 AM", "value": "10-11"},
            {"label": "11:00 AM - 12:00 PM", "value": "11-12"},
            {"label": "12:00 PM - 01:00 PM", "value": "12-13"},
            {"label": "01:00 PM - 02:00 PM", "value": "13-14"},
            {"label": "02:00 PM - 03:00 PM", "value": "14-15"},
            {"label": "03:00 PM - 04:00 PM", "value": "15-16"},
            {"label": "04:00 PM - 05:00 PM", "value": "16-17"},
            {"label": "05:00 PM - 06:00 PM", "value": "17-18"},
            {"label": "06:00 PM - 07:00 PM", "value": "18-19"},
        ]
        today = datetime.now().date()
        selected_date = datetime.strptime(interview_date, "%Y-%m-%d").date()
        current_hour = (datetime.now()+ timedelta(hours=5, minutes=30)).hour

        conditions = []
        if applicant_id:
            conditions = [['applicant_id', '=', int(applicant_id)]]
        else:
            conditions = [['job_id', '=', int(job_post_id)]]
        applied_records = models.execute_kw(
            odoo_db,
            uid,
            odoo_password,
            'applied.jobs',
            'search_read',
            [conditions],
            {
                'fields': ['applicant_id']
            }
        )

        applicant_ids = [
            rec['applicant_id'][0]
            for rec in applied_records
            if rec.get('applicant_id')
        ]
        # Get applicants for this job
        applicants = models.execute_kw(
            odoo_db,
            uid,
            odoo_password,
            'hr.applicant',
            'read',
            [applicant_ids],
            {
                'fields': ['partner_id']
            }
        )

        partner_ids = [
            app['partner_id'][0]
            for app in applicants
            if app.get('partner_id')
        ]

        if not partner_ids:
            return Response({
                "status": True,
                "slots": [
                    {
                        **slot,
                        "available": True
                    }
                    for slot in time_slots
                ]
            })

        print(partner_ids)
        # Get calendar events for those applicants
        events = models.execute_kw(
            odoo_db,
            uid,
            odoo_password,
            'calendar.event',
            'search_read',
            [[
                ['partner_ids', 'in', partner_ids],
                ['job_post_id', '=', int(job_post_id)],
                ['start', '>=', f'{interview_date} 00:00:00'],
                ['start', '<=', f'{interview_date} 23:59:59']
            ]],
            {
                'fields': ['start']
            }
        )
        print(events)

        booked_slots = []

        for event in events:
            start = event.get('start')

            if not start:
                continue
            start_dt = datetime.strptime(start, "%Y-%m-%d %H:%M:%S")

            start_dt = start_dt + timedelta(hours=5, minutes=30)

            hour = start_dt.hour

            slot_map = {
                9: '09-10',
                10: '10-11',
                11: '11-12',
                12: '12-13',
                13: '13-14',
                14: '14-15',
                15: '15-16',
                16: '16-17',
                17: '17-18',
                18: '18-19'
            }

            if hour in slot_map:
                booked_slots.append(slot_map[hour])

        response_slots = []

        for slot in time_slots:
            available = slot["value"] not in booked_slots
            # If selected date is today, mark past slots as unavailable
            if selected_date == today:
                start_hour = int(slot["value"].split("-")[0])
                if start_hour < current_hour:
                    available = False
            response_slots.append({
                "label": slot["label"],
                "value": slot["value"],
                "available": available
            })

        return Response({
            "status": True,
            "slots": response_slots
        })

    except Exception as e:
        return Response({
            "status": False,
            "message": str(e)
        })


@api_view(['POST'])
def update_calendar_event(request):
    data = request.data
    event_id = data.get('event_id')
    status = data.get('status','')
    selected_date = data.get('selected_date')
    selected_time = data.get('selected_time')
    user_id = data.get('user_id')
    applicant_id = data.get('applicant_id','')
    try:

        if selected_date and selected_date != 'null' and selected_time and selected_time != 'null':
            start_hour, end_hour = selected_time.split("-")

            start_dt = datetime.strptime(
                f"{selected_date} {start_hour}:00",
                "%d-%m-%Y %H:%M"
            )

            end_dt = datetime.strptime(
                f"{selected_date} {end_hour}:00",
                "%d-%m-%Y %H:%M"
            )
            start_dt_utc = start_dt - timedelta(hours=5, minutes=30)
            end_dt_utc = end_dt - timedelta(hours=5, minutes=30)
            with connection.cursor() as cursor:
                cursor.execute("""select id from calendar_event where id=%s""", [event_id])
                rec = cursor.fetchone()
                if not rec:
                    return Response({
                        "status": False,
                        "message": 'Event does not exist!'
                    })

                start = start_dt_utc.strftime('%Y-%m-%d %H:%M:%S')
                stop = end_dt_utc.strftime('%Y-%m-%d %H:%M:%S')
                cursor.execute("""update calendar_event set start=%s,stop=%s,start_datetime=%s where id=%s""",
                               [start,stop,start,event_id])
                return Response({"status": True,"message": 'Updated Successfully!','event_id':event_id,'event_start':start_dt,'event_stop':end_dt,'preferred_datetime_status':'Not Accepted'})
        if status:
            with connection.cursor() as cursor:
                cursor.execute("""select id,start,stop,start_datetime,job_post_id from calendar_event where id=%s""", [event_id])
                rec = cursor.fetchone()
                start_time = rec[1] + timedelta(hours=5, minutes=30) if rec[1] else None
                stop_time = rec[2] + timedelta(hours=5, minutes=30) if rec[2] else None

                if applicant_id:
                    cursor.execute("""select B.name,A.id as user_id from res_users A left join res_partner B on A.partner_id=B.id left join hr_applicant C on C.partner_id=B.id where C.id=%s""", [applicant_id])
                    user_name = cursor.fetchone()
                    print(user_name)

                    session = LiveSessionJobs.objects.filter(livesession__applicant_id=applicant_id,job_id=rec[4],).order_by('-id').first()
                    room_name = f'Interview-{user_id}-{user_name[0]}-{rec[4]}'
                    print(room_name,session)

                    if not session:
                        session_job = LiveSession.objects.filter(applicant_id=applicant_id).first()
                        print(session_job)
                        session = LiveSessionJobs.objects.create(job_id=rec[4],
                            room_name=room_name,livesession_id=session_job.id,meet_status='scheduled',scheduled_at=start_time)
                    else:
                        session.meet_status = 'scheduled'
                        session.scheduled_at = start_time
                        session.save()

                cursor.execute("""update calendar_event set preferred_datetime_status=%s where id=%s""",[status,event_id])
            return Response({"status": True,"message": 'Updated Successfully!','event_id':event_id,'event_start':start_time,'event_stop':stop_time,'preferred_datetime_status':status})
    except Exception as e:
        return Response({
            "status": False,
            "message": str(e)
        })


@api_view(['POST'])
def terms_conditions(request):
    try:
        user_id = request.data.get('user_id')
        tc_status = request.data.get('terms_conditions_status')

        if user_id is None or user_id == '':
            return JsonResponse({
                "status": "failure",
                "message": "user_id is required"
            }, status=400)

        try:
            user_id = int(user_id)
        except (TypeError, ValueError):
            return JsonResponse({
                "status": "failure",
                "message": "Invalid user_id"
            }, status=400)

        ALLOWED_STATUSES = ('accepted', 'rejected', 'pending')

        if tc_status is None or tc_status == '':
            return JsonResponse({
                "status": "failure",
                "message": "terms_conditions_status is required"
            }, status=400)

        if not isinstance(tc_status, str) or tc_status.strip().lower() not in ALLOWED_STATUSES:
            return JsonResponse({
                "status": "failure",
                "message": "Invalid terms_conditions_status"
            }, status=400)

        tc_status = tc_status.strip().lower()

        with connection.cursor() as cursor:
            cursor.execute(
                "SELECT id FROM res_users WHERE id = %s",
                [user_id]
            )

            if not cursor.fetchone():
                return JsonResponse({
                    "status": "failure",
                    "message": "User not found"
                }, status=404)

            cursor.execute(
                """
                UPDATE res_users
                SET terms_conditions_status = %s
                WHERE id = %s
                """,
                [tc_status, user_id]
            )

            connection.commit()

        return JsonResponse({
            "status": "success",
            "message": "Terms and Conditions updated successfully",
            "user_id": user_id,
            "terms_conditions_status": tc_status
        }, status=200)

    except Exception as e:
        return JsonResponse({
            "status": "failure",
            "message": str(e)
        }, status=500)


@api_view(['POST'])
@permission_classes([AllowAny])
def terms_conditions_report(request):
    try:
        company_id_raw = request.data.get('company_id')
        role_id_raw = request.data.get('role_id')
        tc_status_filter = request.data.get('terms_conditions_status')

        company_id = None
        role_id = None

        if company_id_raw is not None and company_id_raw != '':
            try:
                company_id = int(company_id_raw)
            except (TypeError, ValueError):
                return JsonResponse({
                    "status": "failure",
                    "message": "Invalid company_id"
                }, status=400)

        if role_id_raw is not None and role_id_raw != '':
            try:
                role_id = int(role_id_raw)
            except (TypeError, ValueError):
                return JsonResponse({
                    "status": "failure",
                    "message": "Invalid role_id"
                }, status=400)

        # Validate optional terms_conditions_status filter
        ALLOWED_STATUSES = ('accepted', 'rejected', 'pending')
        if tc_status_filter is not None and tc_status_filter != '':
            if not isinstance(tc_status_filter, str) or tc_status_filter.strip().lower() not in ALLOWED_STATUSES:
                return JsonResponse({
                    "status": "failure",
                    "message": "Invalid terms_conditions_status filter. Allowed values: accepted, rejected, pending"
                }, status=400)
            tc_status_filter = tc_status_filter.strip().lower()
        else:
            tc_status_filter = None

        distinct_clause = "DISTINCT" if role_id is not None else ""
        query = f"""
            SELECT {distinct_clause}
                A.id AS user_id,
                B.name AS user_name,
                B.email AS mail_id,
                COALESCE(NULLIF(TRIM(B.phone), ''), B.mobile) AS phone_number,
                A.terms_conditions_status AS terms_conditions_status
            FROM res_users A
            INNER JOIN res_partner B ON A.partner_id = B.id
        """
        params = []

        if role_id is not None:
            query += " INNER JOIN res_groups_users_rel R ON R.uid = A.id AND R.gid = %s"
            params.append(role_id)

        where_clauses = []
        if company_id is not None:
            where_clauses.append("A.company_id = %s")
            params.append(company_id)

        if tc_status_filter is not None:
            where_clauses.append("A.terms_conditions_status = %s")
            params.append(tc_status_filter)

        if where_clauses:
            query += " WHERE " + " AND ".join(where_clauses)

        query += " ORDER BY A.id"

        with connection.cursor() as cursor:
            cursor.execute(query, params)
            columns = [col[0] for col in cursor.description]
            rows = cursor.fetchall()

        data = []
        for row in rows:
            record = dict(zip(columns, row))

            data.append({
                "user_id": record.get("user_id"),
                "user_name": record.get("user_name") or "",
                "mail_id": record.get("mail_id") or "",
                "phone_number": record.get("phone_number") or "",
                "terms_conditions_status": record.get("terms_conditions_status") or "pending",
            })

        return JsonResponse({
            "status": "success",
            "data": data
        }, status=200)

    except Exception as e:
        return JsonResponse({
            "status": "failure",
            "message": str(e)
        }, status=500)

#company details api
@api_view(['GET'])
def get_company_details(request):
    try:
        common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")

        uid = common.authenticate(
            odoo_db,
            odoo_username,
            odoo_password,
            {}
        )

        if not uid:
            return Response({
                "status": False,
                "message": "Odoo Authentication Failed"
            })

        models = xmlrpc.client.ServerProxy(
            f"{odoo_url}/xmlrpc/2/object"
        )

        companies = models.execute_kw(
            odoo_db,
            uid,
            odoo_password,
            'res.company',
            'search_read',
            [[]],
            {
                'fields': ['id', 'name'],
                'order': 'name asc'
            }
        )

        company_data = [
            {
                "company_id": company.get("id"),
                "company_name": str(company.get("name", "")).strip()
            }
            for company in companies
        ]

        return Response({
            "status": True,
            "message": "Company details fetched successfully",
            "data": company_data
        })

    except Exception as e:
        return Response({
            "status": False,
            "message": str(e)
        })

@api_view(['GET'])
def get_calendar_events_by_user_id(request):
    data = request.GET
    user_id = data.get('user_id','')
    try:
        with connection.cursor() as cursor:
            query = """SELECT 
                    ha.id AS applicant_id,
                    rp.name AS candidate_name,
                    ce.id AS event_id,
                    ce.name AS interview_title,
                    ce.start,
                    ce.stop,ce.preferred_datetime_status,ce.write_uid as event_updated_by,
                    lsj.id as scheduled_meet_id,lsj.scheduled_at, lsj.meet_status,lsj.room_name,hj.id as job_id,hj.name as job_name,
                    lsj.email_status,ha.email_from,stage.id as stage_id,stage.name as stage_name,lsj.interview_type
                FROM hr_applicant ha
                JOIN applied_jobs aj ON aj.applicant_id = ha.id
                JOIN hr_recruitment_stage stage ON aj.stage_id = stage.id
                JOIN hr_job hj ON aj.job_id = hj.id
                left JOIN res_partner rp ON ha.partner_id = rp.id
                left JOIN calendar_event_res_partner_rel cp_rel ON  cp_rel.res_partner_id = rp.id
                left JOIN calendar_event ce ON cp_rel.calendar_event_id = ce.id and ce.job_post_id=hj.id
                left JOIN register_livesession ls ON ls.applicant_id = ha.id
                left JOIN register_livesessionjobs lsj ON ls.id = lsj.livesession_id and hj.id = lsj.job_id
                """

            params=[]
            conditions=[]
            if user_id:
                conditions.append("(hj.create_uid = %s OR hj.hr_responsible_id = %s)")
                params.extend([user_id, user_id])
            conditions.append("(ce.id IS NOT NULL OR lsj.id IS NOT NULL)")
            # conditions.append("lsj.scheduled_at IS NOT NULL")
            if conditions:
                query += " WHERE " + " AND ".join(conditions)
            query+=" ORDER BY ha.id,ce.start DESC;"
            cursor.execute(query,params)
            columns = [column[0] for column in cursor.description]
            mycheck = [dict(zip(columns, row)) for row in cursor.fetchall()]
            for row in mycheck:
                if not row.get("interview_title"):
                    row['interview_title'] = row['job_name']
                if row.get("start"):
                    row["start"] = row["start"] + timedelta(hours=5, minutes=30)

                if row.get("stop"):
                    row["stop"] = row["stop"] + timedelta(hours=5, minutes=30)
                if row.get("scheduled_at"):
                    row["scheduled_at"] = row["scheduled_at"] - timedelta(hours=5, minutes=30)
                    if not row.get('start'):
                        row["start"] = row["scheduled_at"]
                        row["stop"] = row["scheduled_at"] + timedelta(hours=1, minutes=00)


            return Response({'events':mycheck,'meetings':[]})
    except Exception as e:
        return Response({
            "status": "failure",
            "message": str(e)
        }, status=500)


#=====================================================================================#
#=======================TRANSLATION FOR EXISTING VIDEO================================#
#=====================================================================================#

# (Groq, connection, settings, etc. are already imported above)
# ──────────────────────────────────────────────────────────────────────────────
from gtts import gTTS
import pyttsx3
from asgiref.sync import async_to_sync
import edge_tts

LANG_CODE_MAP = {
    "en": "en", "ta": "ta", "hi": "hi", "te": "te",
    "ml": "ml", "kn": "kn", "bn": "bn", "mr": "mr",
}

GTTS_LANG_MAP = {
    "en": "en", "ta": "ta", "hi": "hi", "te": "te",
    "ml": "ml", "kn": "kn", "bn": "bn", "mr": "mr",
}

async def generate_male_voice(text, lang,voice):

    communicate = edge_tts.Communicate(
        text=text,
        voice=voice
    )

    temp_mp3 = tempfile.NamedTemporaryFile(
        suffix=".mp3",
        delete=False
    )

    temp_mp3.close()
    print(temp_mp3.name)
    await communicate.save(temp_mp3.name)

    with open(temp_mp3.name, "rb") as f:
        audio_bytes = f.read()

    os.remove(temp_mp3.name)
    print(len(audio_bytes))

    return base64.b64encode(audio_bytes).decode("utf-8")

def generate_voice_sync(text, lang, voice):
    import asyncio

    loop = asyncio.new_event_loop()

    try:
        asyncio.set_event_loop(loop)

        return loop.run_until_complete(
            generate_male_voice(
                text,
                lang,
                voice
            )
        )
    finally:
        pass

@api_view(['POST'])
def translate_candidate_video(request):
    """
    POST /api/translate-candidate-video/

    Option 1:
    {
        "video_attachment_id": 123,
        "target_lang": "ta"
    }

    Option 2:
    FormData:
        video=<file>
        target_lang=ta
    """

    video_attachment_id = request.data.get('video_attachment_id')
    video = request.FILES.get("video")
    target_lang = request.data.get('target_lang', 'en')
    voice_gender = request.data.get("voice_gender", "female").lower()

    print("=" * 60)
    print("🚀 API HIT: translate_candidate_video")
    print(f"video_attachment_id : {video_attachment_id}")
    print(f"target_lang         : {target_lang}")
    print("=" * 60)

    if not video_attachment_id and not video:
        return Response({
            "success": False,
            "message": "Either video_attachment_id or video is required."
        }, status=status.HTTP_400_BAD_REQUEST)

    tmp_path = None

    try:
        # ----------------------------------------------------
        # Get Video File
        # ----------------------------------------------------
        if video_attachment_id:

            print("📹 Using video from attachment")

            from django.db import connection

            with connection.cursor() as cursor:
                cursor.execute("""
                    SELECT id, name, datas_fname, db_datas
                    FROM ir_attachment
                    WHERE id = %s
                    LIMIT 1
                """, [video_attachment_id])

                attachment = cursor.fetchone()

            if not attachment:
                return Response({
                    "success": False,
                    "message": f"No attachment found for id: {video_attachment_id}"
                }, status=status.HTTP_404_NOT_FOUND)

            _, att_name, datas_fname, db_datas = attachment

            if not db_datas:
                return Response({
                    "success": False,
                    "message": "Video data is empty."
                }, status=status.HTTP_404_NOT_FOUND)

            video_bytes = base64.b64decode(db_datas)

            fname = datas_fname or att_name or "video.mp4"
            ext = os.path.splitext(fname)[1].lower() or ".mp4"

            with tempfile.NamedTemporaryFile(
                suffix=ext,
                delete=False
            ) as tmp:
                tmp.write(video_bytes)
                tmp_path = tmp.name

        else:

            print("📹 Using uploaded file")

            ext = os.path.splitext(video.name)[1].lower() or ".mp4"

            with tempfile.NamedTemporaryFile(
                suffix=ext,
                delete=False
            ) as tmp:

                for chunk in video.chunks():
                    tmp.write(chunk)

                tmp_path = tmp.name

        print(f"✅ Temp file created: {tmp_path}")

        # ----------------------------------------------------
        # Speech To Text
        # ----------------------------------------------------
        client = Groq(api_key=settings.GROQ_API_KEY)

        with open(tmp_path, "rb") as f:
            transcript = client.audio.transcriptions.create(
                file=f,
                model="whisper-large-v3",
                response_format="text"
            )

        english_text = transcript.strip()

        print(f"✅ Transcript Length: {len(english_text)}")

        # ----------------------------------------------------
        # Translation
        # ----------------------------------------------------
        translated_text = english_text

        if target_lang and target_lang.lower() != "en":

            translator = GoogleTranslator(
                source='auto',
                target=target_lang
            )

            if len(english_text) <= 5000:
                translated_text = translator.translate(
                    english_text
                )
            else:
                chunks = [
                    english_text[i:i + 4900]
                    for i in range(
                        0,
                        len(english_text),
                        4900
                    )
                ]

                translated_text = " ".join(
                    translator.translate(chunk)
                    for chunk in chunks
                )

        print(f"✅ Translation completed ({target_lang})")

        # ----------------------------------------------------
        # Text To Speech
        # ----------------------------------------------------
        audio_base64 = None

        try:
            voice = EDGE_TTS_VOICE_MAP.get(voice_gender,"female").get(target_lang,"en-IN-NeerjaNeural")

            audio_base64 = generate_voice_sync(translated_text,target_lang,voice)

            print("audio_base64 length: ", len(audio_base64))
            print("✅ Audio generated using gTTS ")

        except Exception as gtts_err:
            print(f"⚠️  gTTS failed: {gtts_err} — falling back to pyttsx3")
            try:
                tts_engine = pyttsx3.init()
                tts_tmp_path = None
                try:
                    tts_tmp = tempfile.NamedTemporaryFile(suffix='.wav', delete=False)
                    tts_tmp_path = tts_tmp.name
                    tts_tmp.close()
                    tts_engine.save_to_file(translated_text, tts_tmp_path)
                    tts_engine.runAndWait()
                    with open(tts_tmp_path, 'rb') as af:
                        audio_data = af.read()
                    if len(audio_data) > 1000:
                        audio_base64 = base64.b64encode(audio_data).decode('utf-8')
                        print("✅ TTS audio generated via pyttsx3 fallback")
                    else:
                        audio_base64 = None
                        print("⚠️  pyttsx3 produced empty audio — skipping")
                finally:
                    tts_engine.stop()
                    if tts_tmp_path and os.path.exists(tts_tmp_path):
                        os.remove(tts_tmp_path)
            except Exception as pyttsx3_err:
                print(f"⚠️  pyttsx3 also failed: {pyttsx3_err} — returning text only")
                audio_base64 = None

        return Response({
            "success": True,
            "translated_text": translated_text,
            "audio_base64": audio_base64,
            "source_text": english_text,
        }, status=status.HTTP_200_OK)

    except Exception as e:
        print(f"❌ ERROR: {str(e)}")
        return Response({"success": False, "message": f"Translation failed: {str(e)}"},
                        status=status.HTTP_500_INTERNAL_SERVER_ERROR)

    finally:
        if tmp_path and os.path.exists(tmp_path):
            os.remove(tmp_path)
            print("🗑️  Temp file deleted")
            print("=" * 55)


@api_view(['POST'])
def create_job_role(request):
    try:
        data = request.data
        if not data:
            try:
                import json
                data = json.loads(request.body)
            except Exception:
                data = {}

        job_role = data.get("job_role")

        if not job_role:
            return JsonResponse({
                "status": "failure",
                "message": "Job Role is required"
            }, status=400)

        import re
        job_role_cleaned = re.sub(r'\s+', ' ', str(job_role)).strip()

        if len(job_role_cleaned) < 2 or len(job_role_cleaned) > 100:
            return JsonResponse({
                "status": "failure",
                "message": "Job Role must be between 2 and 100 characters"
            }, status=400)

        from django.utils import timezone
        now = timezone.now()

        from django.db import connection
        with connection.cursor() as cursor:
            cursor.execute(
                """
                SELECT id
                FROM hr_role
                WHERE LOWER(TRIM(name)) = LOWER(TRIM(%s))
                LIMIT 1
                """,
                [job_role_cleaned]
            )
            row = cursor.fetchone()
            if row:
                return JsonResponse({
                    "status": "failure",
                    "message": "Job Role already exists."
                }, status=400)

            cursor.execute(
                """
                INSERT INTO hr_role (name, create_date, write_date)
                VALUES (%s, %s, %s)
                RETURNING id, name
                """,
                [job_role_cleaned, now, now]
            )

            new_row = cursor.fetchone()
            new_id = new_row[0]
            new_name = new_row[1]

            return JsonResponse({
                "status": "success",
                "message": "Job Role created successfully",
                "job_role_id": new_id,
                "job_role_name": new_name
            })

    except Exception as e:
        return JsonResponse({
            "status": "failure",
            "message": str(e)
        }, status=500)


@api_view(['POST'])
def create_skill(request):
    try:
        data = request.data
        if not data:
            try:
                import json
                data = json.loads(request.body)
            except Exception:
                data = {}

        job_role_id = data.get("job_role_id")
        skill_name = data.get("skill_name")

        if not job_role_id:
            return JsonResponse({
                "status": "failure",
                "message": "Job Role ID is required"
            }, status=400)

        if not skill_name:
            return JsonResponse({
                "status": "failure",
                "message": "Skill is required"
            }, status=400)

        import re
        skill_cleaned = re.sub(r'\s+', ' ', str(skill_name)).strip()

        if len(skill_cleaned) < 2 or len(skill_cleaned) > 100:
            return JsonResponse({
                "status": "failure",
                "message": "Skill must be between 2 and 100 characters"
            }, status=400)

        from django.utils import timezone
        now = timezone.now()

        from django.db import connection
        with connection.cursor() as cursor:
            cursor.execute(
                """
                SELECT id FROM hr_role WHERE id = %s LIMIT 1
                """,
                [job_role_id]
            )
            role_row = cursor.fetchone()
            if not role_row:
                return JsonResponse({
                    "status": "failure",
                    "message": "Invalid Job Role ID"
                }, status=400)

            cursor.execute(
                """
                SELECT id
                FROM job_seeker_skill_master
                WHERE LOWER(TRIM(name)) = LOWER(TRIM(%s))
                AND job_role_id = %s
                LIMIT 1
                """,
                [skill_cleaned, job_role_id]
            )
            skill_row = cursor.fetchone()
            if skill_row:
                return JsonResponse({
                    "status": "failure",
                    "message": "Skill already exists"
                }, status=400)

            cursor.execute(
                """
                INSERT INTO job_seeker_skill_master (name, job_role_id, active, create_date, write_date)
                VALUES (%s, %s, %s, %s, %s)
                RETURNING id, name, job_role_id
                """,
                [skill_cleaned, job_role_id, True, now, now]
            )

            new_row = cursor.fetchone()
            new_id = new_row[0]
            new_name = new_row[1]
            new_role_id = new_row[2]

            return JsonResponse({
                "status": "success",
                "message": "Skill created successfully",
                "skill_id": new_id,
                "skill_name": new_name,
                "job_role_id": new_role_id
            })

    except Exception as e:
        return JsonResponse({
            "status": "failure",
            "message": str(e)
        }, status=500)



@api_view(['POST'])
def addcomments(request):
    try:

        applicant_id = request.data.get('applicant_id')
        comment_text = request.data.get('comment_text')
        commented_by = request.data.get('commented_by')


        if not applicant_id:
            return Response({
                "status": "error",
                "message": "applicant_id is required"
            }, status=400)


        # Check applicant exists
        with connection.cursor() as cursor:

            cursor.execute(
                """
                SELECT id 
                FROM hr_applicant 
                WHERE id = %s
                """,
                [applicant_id]
            )

            applicant = cursor.fetchone()


        if not applicant:
            return Response({
                "status": "error",
                "message": f"Applicant with id {applicant_id} does not exist"
            }, status=400)



        if not comment_text:
            return Response({
                "status": "error",
                "message": "comment_text is required"
            }, status=400)



        if not commented_by:
            return Response({
                "status": "error",
                "message": "commented_by is required"
            }, status=400)



        comment_date = datetime.now().date()
        comment_time = datetime.now().strftime("%I.%M %p")
        sequence = 10



        with connection.cursor() as cursor:

            cursor.execute("""
                INSERT INTO applicant_comment
                (
                    applicant_id,
                    sequence,
                    comment_date,
                    comment_time,
                    comment_text,
                    commented_by
                )
                VALUES (%s,%s,%s,%s,%s,%s)
                RETURNING id
            """,
            [
                applicant_id,
                sequence,
                comment_date,
                comment_time,
                comment_text,
                commented_by
            ])


            comment_id = cursor.fetchone()[0]



        return Response({
            "status": "success",
            "message": "Comment added successfully",
            "comment_id": comment_id
        }, status=201)



    except Exception as e:

        return Response({
            "status":"error",
            "message":str(e)
        }, status=500)
#-------Monitoring API--------
from django.http import JsonResponse
from django.views.decorators.csrf import csrf_exempt
from django.views.decorators.http import require_GET

@csrf_exempt
@require_GET
def health_check(request):
    return JsonResponse({'status': 'ok'})




#============================================================================#
#=======================VISUAL INSPECTION API================================#
#============================================================================#



import os
import re
import base64
import json
import tempfile
from datetime import datetime
from rest_framework.parsers import MultiPartParser, FormParser

from django.conf import settings
from rest_framework.views import APIView
from rest_framework.response import Response
from rest_framework import status
from groq import Groq


GROQ_MODEL = "qwen/qwen3.6-27b"

INSPECTION_PROMPT = """You are a professional equipment inspector. Analyze this image carefully and generate a structured visual inspection report.

Detect and evaluate the following:
1. Equipment type (what object/equipment is visible)
2. Overall condition: must be exactly one of — Good, Fair, Poor
3. Rust percentage: estimate as a percentage string like "0%", "25%", "60%" etc. If none, say "0%"
4. Scratches: must be exactly one of — None, Minor, Major
5. Cracks: must be exactly one of — None, Minor, Major
6. Corrosion: must be exactly one of — None, Low, Medium, High
7. Surface damage: brief description of any visible surface damage
8. Recommendation: one clear maintenance recommendation sentence
9. Confidence score: your confidence in this report as a decimal between 0.0 and 1.0

Respond ONLY with a valid JSON object. No explanation, no extra text, no markdown. Exactly this format:
{
  "equipment": "string",
  "overall_condition": "Good|Fair|Poor",
  "rust_percentage": "0%",
  "scratches": "None|Minor|Major",
  "cracks": "None|Minor|Major",
  "corrosion": "None|Low|Medium|High",
  "surface_damage": "string",
  "recommendation": "string",
  "confidence_score": 0.0
}"""


def encode_image_to_base64(file_obj):
    print("[STEP] encode_image_to_base64 → started")
    try:
        file_obj.seek(0)
        encoded = base64.b64encode(file_obj.read()).decode("utf-8")
        print(f"[STEP] encode_image_to_base64 → success | size: {len(encoded)} chars")
        return encoded
    except Exception as e:
        print(f"[ERROR] encode_image_to_base64 → failed | {e}")
        raise


def get_image_mime_type(file_obj):
    name = getattr(file_obj, "name", "").lower()
    print(f"[STEP] get_image_mime_type → filename: {name}")
    if name.endswith(".png"):
        mime = "image/png"
    elif name.endswith(".jpg") or name.endswith(".jpeg"):
        mime = "image/jpeg"
    elif name.endswith(".webp"):
        mime = "image/webp"
    elif name.endswith(".gif"):
        mime = "image/gif"
    else:
        mime = "image/jpeg"
    print(f"[STEP] get_image_mime_type → resolved to: {mime}")
    return mime


def extract_video_frames(video_file, max_frames=5):
    print("[STEP] extract_video_frames → started")
    try:
        import subprocess

        frames = []
        with tempfile.TemporaryDirectory() as tmpdir:
            video_path = os.path.join(tmpdir, "input_video")
            print(f"[STEP] extract_video_frames → saving video to temp: {video_path}")

            with open(video_path, "wb") as f:
                for chunk in video_file.chunks():
                    f.write(chunk)
            print("[STEP] extract_video_frames → video saved to temp")

            output_pattern = os.path.join(tmpdir, "frame_%03d.jpg")
            print("[STEP] extract_video_frames → running ffmpeg")

            result = subprocess.run(
                [
                    "ffmpeg", "-i", video_path,
                    "-vf", "fps=1/3,scale=1280:-1",
                    "-vframes", str(max_frames),
                    "-q:v", "4",
                    output_pattern,
                    "-y", "-loglevel", "error"
                ],
                check=True,
                capture_output=True
            )
            print("[STEP] extract_video_frames → ffmpeg done")

            frame_files = sorted([
                f for f in os.listdir(tmpdir) if f.startswith("frame_")
            ])[:max_frames]

            print(f"[STEP] extract_video_frames → frames found: {len(frame_files)}")

            for frame_file in frame_files:
                frame_path = os.path.join(tmpdir, frame_file)
                with open(frame_path, "rb") as f:
                    frames.append(base64.b64encode(f.read()).decode("utf-8"))

        print(f"[STEP] extract_video_frames → success | total frames encoded: {len(frames)}")
        return frames

    except Exception as e:
        print(f"[ERROR] extract_video_frames → failed | {e}")
        return []


def call_groq_vision(image_base64, mime_type="image/jpeg"):
    print(f"[STEP] call_groq_vision → started | mime: {mime_type}")
    try:
        client = Groq(api_key=settings.GROQ_API_KEY)
        print("[STEP] call_groq_vision → Groq client created")

        print(f"[STEP] call_groq_vision → sending request to model: {GROQ_MODEL}")
        response = client.chat.completions.create(
            model=GROQ_MODEL,
            messages=[
                {
                    "role": "user",
                    "content": [
                        {
                            "type": "image_url",
                            "image_url": {
                                "url": f"data:{mime_type};base64,{image_base64}"
                            }
                        },
                        {
                            "type": "text",
                            "text": INSPECTION_PROMPT
                        }
                    ]
                }
            ],
            temperature=0.1,
            max_tokens=1024,
        )
        print("[STEP] call_groq_vision → response received from Groq")

        raw = response.choices[0].message.content.strip()
        print(f"[STEP] call_groq_vision → raw AI response:\n{raw}")

        # Strip Qwen3 <think>...</think> reasoning blocks before JSON parse
        raw = re.sub(r"<think>.*?</think>", "", raw, flags=re.DOTALL).strip()
        raw = re.sub(r"```json|```", "", raw).strip()
        print("[STEP] call_groq_vision → cleaned response, parsing JSON")

        parsed = json.loads(raw)
        print(f"[STEP] call_groq_vision → JSON parsed successfully | keys: {list(parsed.keys())}")
        return parsed

    except json.JSONDecodeError as e:
        print(f"[ERROR] call_groq_vision → JSON parse failed | raw was: {raw} | error: {e}")
        raise
    except Exception as e:
        print(f"[ERROR] call_groq_vision → failed | {e}")
        raise


def aggregate_frame_results(results):
    print(f"[STEP] aggregate_frame_results → started | frames to aggregate: {len(results)}")
    if not results:
        print("[ERROR] aggregate_frame_results → no results to aggregate")
        return None

    condition_rank = {"Good": 1, "Fair": 2, "Poor": 3}
    severity_rank = {"None": 0, "Low": 1, "Minor": 1, "Medium": 2, "Major": 3, "High": 3}

    worst = results[0].copy()

    for i, r in enumerate(results[1:], start=2):
        print(f"[STEP] aggregate_frame_results → comparing frame {i}")
        if condition_rank.get(r.get("overall_condition", "Good"), 1) > condition_rank.get(worst.get("overall_condition", "Good"), 1):
            worst["overall_condition"] = r["overall_condition"]

        try:
            current_rust = int(re.sub(r"[^0-9]", "", worst.get("rust_percentage", "0")))
            new_rust = int(re.sub(r"[^0-9]", "", r.get("rust_percentage", "0")))
            if new_rust > current_rust:
                worst["rust_percentage"] = r["rust_percentage"]
        except Exception as e:
            print(f"[WARN] aggregate_frame_results → rust % compare failed | {e}")

        for field in ["scratches", "cracks"]:
            if severity_rank.get(r.get(field, "None"), 0) > severity_rank.get(worst.get(field, "None"), 0):
                worst[field] = r[field]

        if severity_rank.get(r.get("corrosion", "None"), 0) > severity_rank.get(worst.get("corrosion", "None"), 0):
            worst["corrosion"] = r["corrosion"]

    worst["confidence_score"] = round(
        sum(r.get("confidence_score", 0.5) for r in results) / len(results), 2
    )

    damage_notes = list({r.get("surface_damage", "") for r in results if r.get("surface_damage")})
    worst["surface_damage"] = " | ".join(damage_notes[:2])

    print(f"[STEP] aggregate_frame_results → done | final condition: {worst.get('overall_condition')}")
    return worst


class VisualInspectionAPIView(APIView):
    permission_classes = [AllowAny]
    authentication_classes = []
    parser_classes = [MultiPartParser, FormParser]

    def post(self, request):
        # Prevent session save during long video processing
        request.session.modified = False
        print("\n" + "="*60)
        print("[START] VisualInspectionAPIView → POST request received")
        print("="*60)

        media_file = request.FILES.get("media")
        media_type = request.data.get("media_type", "image").lower()

        # Auto-detect video by file extension even if media_type not passed
        if media_file:
            filename = media_file.name.lower()
            if filename.endswith((".mp4", ".mov", ".avi", ".mkv", ".webm", ".3gp")):
                print(f"[STEP] auto-detected video file by extension → overriding media_type to 'video'")
                media_type = "video"
        equipment_name = request.data.get("equipment_name", "")
        location = request.data.get("location", "")
        inspected_by = request.data.get("inspected_by", "")

        print(f"[STEP] request params → media_type: {media_type} | equipment: {equipment_name} | location: {location} | inspected_by: {inspected_by}")

        if not media_file:
            print("[ERROR] No media file in request")
            return Response(
                {"error": "No media file provided. Send an image or video as 'media'."},
                status=status.HTTP_400_BAD_REQUEST
            )

        print(f"[STEP] media file received → name: {media_file.name} | size: {media_file.size} bytes | content_type: {media_file.content_type}")

        try:
            frames_analyzed = 1
            report_data = None

            if media_type in ["image", "live_frame"]:
                print(f"[STEP] processing as: {media_type}")
                image_b64 = encode_image_to_base64(media_file)
                mime_type = get_image_mime_type(media_file)
                report_data = call_groq_vision(image_b64, mime_type)

            elif media_type == "video":
                print("[STEP] processing as: video")
                frames = extract_video_frames(media_file, max_frames=5)

                if not frames:
                    print("[ERROR] No frames extracted from video")
                    return Response(
                        {"error": "Could not extract frames from video. Make sure ffmpeg is installed on the server."},
                        status=status.HTTP_400_BAD_REQUEST
                    )

                frames_analyzed = len(frames)
                print(f"[STEP] analyzing {frames_analyzed} frames individually")

                frame_results = []
                for i, frame_b64 in enumerate(frames, start=1):
                    print(f"[STEP] calling Groq for frame {i}/{frames_analyzed}")
                    try:
                        result = call_groq_vision(frame_b64, "image/jpeg")
                        frame_results.append(result)
                        print(f"[STEP] frame {i} → condition: {result.get('overall_condition')} | rust: {result.get('rust_percentage')}")
                    except Exception as e:
                        print(f"[WARN] frame {i} analysis failed → {e}")
                        continue

                if not frame_results:
                    print("[ERROR] All frames failed Groq analysis")
                    return Response(
                        {"error": "AI could not analyze any video frames."},
                        status=status.HTTP_500_INTERNAL_SERVER_ERROR
                    )

                report_data = aggregate_frame_results(frame_results)

            else:
                print(f"[ERROR] Invalid media_type received: {media_type}")
                return Response(
                    {"error": "Invalid media_type. Use 'image', 'video', or 'live_frame'."},
                    status=status.HTTP_400_BAD_REQUEST
                )

            if equipment_name:
                report_data["equipment"] = equipment_name
                print(f"[STEP] equipment name overridden to: {equipment_name}")

            response_payload = {
                "status": "success",
                "equipment": report_data.get("equipment", "Unknown equipment"),
                "overall_condition": report_data.get("overall_condition", "Fair"),
                "rust_percentage": report_data.get("rust_percentage", "0%"),
                "scratches": report_data.get("scratches", "None"),
                "cracks": report_data.get("cracks", "None"),
                "corrosion": report_data.get("corrosion", "None"),
                "surface_damage": report_data.get("surface_damage", "None detected"),
                "recommendation": report_data.get("recommendation", "No action required."),
                "confidence_score": report_data.get("confidence_score", 0.5),
                "media_type_processed": media_type,
                "frames_analyzed": frames_analyzed,
                "location": location,
                "inspected_by": inspected_by,
                "inspection_datetime": datetime.now().isoformat(),
            }

            print(f"[SUCCESS] Inspection complete → condition: {response_payload['overall_condition']} | rust: {response_payload['rust_percentage']}")
            print("="*60 + "\n")
            return Response(response_payload, status=status.HTTP_200_OK)

        except json.JSONDecodeError:
            print("[ERROR] Final catch → JSON decode error from AI response")
            return Response(
                {"error": "AI returned an unexpected response format. Please try again."},
                status=status.HTTP_500_INTERNAL_SERVER_ERROR
            )
        except Exception as e:
            print(f"[ERROR] Final catch → unexpected error: {e}")
            import traceback
            traceback.print_exc()
            return Response(
                {"error": f"Inspection failed: {str(e)}"},
                status=status.HTTP_500_INTERNAL_SERVER_ERROR
            )





import xmlrpc.client
from rest_framework.views import APIView
from rest_framework.response import Response
from rest_framework import status
from rest_framework.permissions import AllowAny

class SaveVisualInspectionReportAPIView(APIView):
    """
    POST /api/save-inspection-report/

    Accepts the full inspection report JSON and stores it
    in Odoo visual.inspection.report model via XML-RPC.

    Input (JSON body):
        equipment           → equipment_name
        overall_condition   → overall_condition
        rust_percentage     → rust_percentage
        scratches           → scratches
        cracks              → cracks
        corrosion           → corrosion
        surface_damage      → surface_damage
        recommendation      → recommendation
        confidence_score    → confidence_score
        media_type_processed→ media_type
        frames_analyzed     → frames_analyzed
        location            → location
        inspected_by        → inspected_by
        inspection_datetime → inspection_date
        api_response_raw    → api_response_raw (optional - full JSON string)
        notes               → notes (optional)
    """

    permission_classes = [AllowAny]
    authentication_classes = []

    def post(self, request):
        print("\n" + "="*60)
        print("[START] SaveVisualInspectionReportAPIView → POST request received")
        print("="*60)

        try:
            data = request.data
            print(f"[STEP] received data keys: {list(data.keys())}")

            print(f"[STEP] connecting to Odoo → {odoo_url} | db: {odoo_db}")

            # 1️⃣ Authenticate
            common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")
            uid = common.authenticate(odoo_db, odoo_username, odoo_password, {})

            if not uid:
                print("[ERROR] Odoo authentication failed")
                return Response(
                    {"status": "error", "message": "Odoo Authentication Failed"},
                    status=status.HTTP_500_INTERNAL_SERVER_ERROR
                )

            print(f"[STEP] Odoo authenticated → uid: {uid}")

            models_proxy = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/object")  # 👈 renamed from `models` to avoid clashing with Django's `models` import
            print("[STEP] Odoo models proxy created")

            # ── Map JSON fields → Odoo fields ─────────────────────────
            inspection_date = data.get("inspection_datetime", "")
            if inspection_date:
                # Remove microseconds if present, Odoo expects YYYY-MM-DD HH:MM:SS
                inspection_date = inspection_date.replace("T", " ").split(".")[0]

            odoo_vals = {
                "equipment_name":   str(data.get("equipment", "") or ""),
                "overall_condition": str(data.get("overall_condition", "") or ""),
                "rust_percentage":  str(data.get("rust_percentage", "0%") or "0%"),
                "scratches":        str(data.get("scratches", "None") or "None"),
                "cracks":           str(data.get("cracks", "None") or "None"),
                "corrosion":        str(data.get("corrosion", "None") or "None"),
                "surface_damage":   str(data.get("surface_damage", "") or ""),
                "recommendation":   str(data.get("recommendation", "") or ""),
                "confidence_score": float(data.get("confidence_score", 0.0) or 0.0),
                "media_type":       str(data.get("media_type_processed", "image") or "image"),
                "frames_analyzed":  int(data.get("frames_analyzed", 0) or 0),
                "location":         str(data.get("location", "") or ""),
                "inspected_by":     str(data.get("inspected_by", "") or ""),
                "inspection_date":  inspection_date,
                "state":            "completed",
                "ai_model_used":    "meta-llama/llama-4-scout-17b-16e-instruct",
                "api_response_raw": str(data.get("api_response_raw", "") or ""),
                "notes":            str(data.get("notes", "") or ""),
            }

            print(f"[STEP] mapped Odoo values → equipment: {odoo_vals['equipment_name']} | condition: {odoo_vals['overall_condition']}")

            # ── Create record in Odoo ─────────────────────────────────
            record_id = models_proxy.execute_kw(
                odoo_db, uid, odoo_password,
                "visual.inspection.report",
                "create",
                [odoo_vals]
            )

            print(f"[SUCCESS] Odoo record created → ID: {record_id}")
            print("="*60 + "\n")

            return Response(
                {
                    "status": "success",
                    "message": "Inspection report saved successfully.",
                    "odoo_record_id": record_id,
                    "report_reference": f"VIR/{record_id}",
                },
                status=status.HTTP_201_CREATED
            )

        except xmlrpc.client.Fault as e:
            print(f"[ERROR] Odoo XML-RPC fault → {e.faultCode}: {e.faultString}")
            return Response(
                {"error": f"Odoo error: {e.faultString}"},
                status=status.HTTP_500_INTERNAL_SERVER_ERROR
            )
        except ConnectionRefusedError:
            print("[ERROR] Cannot connect to Odoo — connection refused")
            return Response(
                {"error": "Cannot connect to Odoo. Make sure Odoo is running and ODOO_URL is correct in settings."},
                status=status.HTTP_500_INTERNAL_SERVER_ERROR
            )
        except Exception as e:
            print(f"[ERROR] Unexpected error → {e}")
            import traceback
            traceback.print_exc()
            return Response(
                {"error": f"Failed to save report: {str(e)}"},
                status=status.HTTP_500_INTERNAL_SERVER_ERROR
            )


from django.core.mail import EmailMessage
@csrf_exempt
def send_interview_invite(request):

    if request.method != "POST":
        return JsonResponse({"error": "POST only","success": False,}, status=405)

    data = json.loads(request.body)

    candidate_email = data["candidate_email"]
    applicant_id = data["applicant_id"]
    job_id = data["job_id"]
    candidate_name = data["candidate_name"]
    interviewer_name = data["interviewer_name"]
    interview_date = data["interview_date"]
    start_time = data["start_time"]
    end_time = data["end_time"]
    meeting_link = data["meeting_link"]

    start = datetime.strptime(
        f"{interview_date} {start_time}",
        "%Y-%m-%d %H:%M"
    )

    end = datetime.strptime(
        f"{interview_date} {end_time}",
        "%Y-%m-%d %H:%M"
    )

    uid = str(uuid.uuid4())

    ics = f"""BEGIN:VCALENDAR
VERSION:2.0
PRODID:-//Interview Scheduler//EN
METHOD:REQUEST
BEGIN:VEVENT
UID:{uid}
DTSTAMP:{datetime.utcnow().strftime('%Y%m%dT%H%M%SZ')}
DTSTART:{start.strftime('%Y%m%dT%H%M%S')}
DTEND:{end.strftime('%Y%m%dT%H%M%S')}
SUMMARY:Interview
DESCRIPTION:Interview with {candidate_name}
LOCATION:{meeting_link}
STATUS:CONFIRMED
SEQUENCE:0
END:VEVENT
END:VCALENDAR
"""

    email = EmailMessage(
        subject="Interview Invitation",
        body=f"""
Hi {candidate_name},

Your interview has been scheduled.

Interviewer : {interviewer_name}

Date : {interview_date}

Time : {start_time} - {end_time}

Meeting Link:
{meeting_link}

Regards,
HR Team
""",
        to=[candidate_email],
    )

    email.attach(
        "InterviewInvite.ics",
        ics,
        "text/calendar"
    )

    session = LiveSessionJobs.objects.filter(livesession__applicant_id=applicant_id,job_id=job_id,).order_by('-id').first()
    try:
        sent = email.send()

        if sent == 1:
            session.email_status = "Sent"
            session.email_sent_at = timezone.now()
            session.email_error = ""
        else:
            session.email_status = "Failed"
            session.email_error = "Email was not sent"

        session.save()

    except Exception as e:
        session.email_status = "Failed"
        session.email_error = str(e)
        session.save()

    return JsonResponse({
        "message": "Invitation Sent Successfully","status":True
    })









from django.db import connection
from django.http import JsonResponse
@csrf_exempt
def view_jobs_in_table(request):
    """
    GET /api/jobs/view-in-table
    Returns jobs grouped as City -> Area -> Job Role with counts at each level.
    Splitting logic (work_location -> area, city) is handled here.
    """
    try:
        with connection.cursor() as cursor:
            cursor.execute("""
                SELECT work_location, name
                FROM hr_job
                WHERE work_location IS NOT NULL
                  AND work_location != ''
            """)
            rows = cursor.fetchall()

        print("Total hr_job rows fetched:", len(rows))

        city_map = {}

        for work_location, job_name in rows:
            if not work_location or not work_location.strip():
                continue

            parts = [p.strip() for p in work_location.split(',') if p.strip()]

            if len(parts) >= 2:
                area = parts[0]
                city = parts[-1]
            elif len(parts) == 1:
                area = parts[0]
                city = parts[0]
            else:
                continue

            role = (job_name or "Unknown").strip()

            city_map.setdefault(city, {})
            city_map[city].setdefault(area, {})
            city_map[city][area].setdefault(role, 0)
            city_map[city][area][role] += 1

        result = []
        for city, areas in city_map.items():
            area_list = []
            city_total = 0

            for area, jobs in areas.items():
                job_list = []
                area_total = 0

                for role, role_count in jobs.items():
                    job_list.append({"role": role, "role_count": role_count})
                    area_total += role_count

                area_list.append({
                    "area": area,
                    "role_count": area_total,
                    "jobs": job_list
                })
                city_total += area_total

            result.append({
                "city": city,
                "role_count": city_total,
                "areas": area_list
            })

        print("Cities grouped:", len(result))

        return JsonResponse(result, safe=False, status=200)

    except Exception as e:
        print("Error in view_jobs_in_table:", str(e))
        return JsonResponse({"error": str(e)}, status=500)


@api_view(['GET'])
def get_subscription_plan_details(request):
    plan_type = request.GET.get('plan_type','')
    country = request.GET.get('country','IN')
    user_id = request.GET.get('user_id',None)
    with connection.cursor() as cursor:
        query = """SELECT A.plan_type,
                json_agg(json_build_object('id', A.id,'name', A.name,'duration', A.duration,'duration_type', A.duration_type,
                        'job_credits', A.job_credits,'database_credits', A.credits,'final_price', A.final_price, 'original_price',A.original_price,'discount_percentage',A.discount_percentage,
                        'credit_valid_days', A.credit_valid_days ,'job_live_days',A.job_live_days,'is_highlighted',A.is_highlighted,'plan_type',A.plan_type,
                        'country_name',B.name,'country_id',B.id,'currency_symbol',C.symbol,
                        'already_purchased',
                        CASE
                            WHEN %s IS NULL THEN FALSE
                            ELSE EXISTS (
                                SELECT 1
                                FROM subscribed_details us
                                WHERE us.user_id = %s
                                  AND us.plan_id = A.id
                                  AND us.payment_status = 'paid'
                                  AND (
                                      us.expiry_date >= CURRENT_DATE
                                      OR us.balance_job_credits > 0
                                      OR us.balance_database_credits > 0
                                  )
                            )
                        END,
                        'payment_pending',
                            CASE
                                WHEN %s IS NULL THEN FALSE
                                ELSE EXISTS (
                                    SELECT 1
                                    FROM subscribed_details us
                                    WHERE us.user_id = %s
                                      AND us.plan_id = A.id
                                      AND us.payment_status = 'pending'
                                )
                        END)
                ) AS plans FROM subscription_plan A left join res_country B on A.country_id=B.id
                left join res_currency C on c.id=B.currency_id"""
        params = [user_id,user_id,user_id,user_id]
        conditions = []

        if plan_type:
            conditions.append("A.plan_type = %s")
            params.append(plan_type)
        if country:
            conditions.append("B.code = %s")
            params.append(country)
        conditions.append("A.active = TRUE")
        if conditions:
            query += " WHERE " + " AND ".join(conditions)

        query += " GROUP BY A.plan_type ORDER BY A.plan_type;"        
        cursor.execute(query,params)
        columns = [column[0] for column in cursor.description]
        mycheck = [dict(zip(columns, row)) for row in cursor.fetchall()]
        return Response(mycheck)


@api_view(['GET'])
@permission_classes([AllowAny])
def get_screenshots(request):
    """
    GET /api/screenshots/
      - Returns complete hierarchy of scripts, timestamps, and all their images.
    GET /api/screenshots/?script=<script_name>
      - Returns timestamp run folders for the given script.
    GET /api/screenshots/?script=<script_name>&timestamp=<timestamp>[&image_count=<number>]
      - Returns a list of images for a specific timestamp. image_count limits the returned images.
    GET /api/screenshots/?script=<script_name>&timestamp=<timestamp>&file=<filename>
      - Serves the actual image binary stream.
    """
    try:
        base_path = _get_pytest_screenshot_path()
        if not base_path:
            return JsonResponse({
                "success": False,
                "error": "PYTEST_SCREENSHOT_PATH environment variable is not configured."
            }, status=500)

        script = request.query_params.get('script') or request.GET.get('script')

        # ---------------------------------------------------------
        # Case 0: No script provided -> return complete hierarchy
        # ---------------------------------------------------------
        if not script or not script.strip():
            if not os.path.exists(base_path) or not os.path.isdir(base_path):
                return JsonResponse({
                    "success": False,
                    "error": f"Screenshot base path '{base_path}' not found."
                }, status=404)

            script_folders = sorted([
                f for f in os.listdir(base_path)
                if os.path.isdir(os.path.join(base_path, f))
            ])

            scripts_data = []
            for script_name in script_folders:
                script_dir = os.path.join(base_path, script_name)
                ts_folders = [
                    d for d in os.listdir(script_dir)
                    if os.path.isdir(os.path.join(script_dir, d))
                ]
                ts_folders.sort(reverse=True)

                runs = []
                for ts_name in ts_folders:
                    ts_dir = os.path.join(script_dir, ts_name)
                    image_files = _get_sorted_image_files(ts_dir)
                    
                    images_list = _build_image_list(
                        request=request, 
                        script_name=script_name, 
                        timestamp_name=ts_name, 
                        image_files=image_files, 
                        limit=None  # image_count does NOT apply globally
                    )

                    runs.append({
                        "timestamp": ts_name,
                        "total_images": len(image_files),
                        "returned_images": len(images_list),
                        "images": images_list
                    })

                scripts_data.append({
                    "script": script_name,
                    "runs": runs
                })

            return JsonResponse({
                "success": True,
                "scripts": scripts_data
            }, status=200)

        # ---------------------------------------------------------
        # Path validation for provided script
        # ---------------------------------------------------------
        script = script.strip()
        if ".." in script or script.startswith("/") or script.startswith("\\"):
            return JsonResponse({"success": False, "error": "Invalid script parameter."}, status=400)

        script_dir = os.path.normpath(os.path.join(base_path, script))
        if not os.path.exists(script_dir) or not os.path.isdir(script_dir):
            return JsonResponse({"success": False, "error": f"Script folder '{script}' not found."}, status=404)

        timestamp = request.query_params.get('timestamp') or request.GET.get('timestamp')
        file_param = request.query_params.get('file') or request.GET.get('file')

        # ---------------------------------------------------------
        # Case 3: Serve the image file directly
        # ---------------------------------------------------------
        if file_param and str(file_param).strip():
            if not timestamp or not timestamp.strip():
                return JsonResponse({"success": False, "error": "Query parameter 'timestamp' is required when requesting a file."}, status=400)

            timestamp = timestamp.strip()
            if ".." in timestamp or timestamp.startswith("/") or timestamp.startswith("\\"):
                return JsonResponse({"success": False, "error": "Invalid timestamp parameter."}, status=400)

            timestamp_dir = os.path.join(script_dir, timestamp)
            if not os.path.exists(timestamp_dir) or not os.path.isdir(timestamp_dir):
                return JsonResponse({"success": False, "error": f"Timestamp folder '{timestamp}' not found."}, status=404)

            filename = str(file_param).strip()
            if ".." in filename or "/" in filename or "\\" in filename:
                return JsonResponse({"success": False, "error": "Invalid file parameter."}, status=400)

            file_path = os.path.join(timestamp_dir, filename)
            if not os.path.exists(file_path) or not os.path.isfile(file_path):
                return JsonResponse({"success": False, "error": f"File '{filename}' not found."}, status=404)

            from django.http import FileResponse
            content_type, _ = mimetypes.guess_type(file_path)
            content_type = content_type or "image/png"
            return FileResponse(open(file_path, "rb"), content_type=content_type)

        # ---------------------------------------------------------
        # Case 1: Only script is provided -> return timestamps
        # ---------------------------------------------------------
        if not timestamp or not timestamp.strip():
            ts_folders = [
                d for d in os.listdir(script_dir)
                if os.path.isdir(os.path.join(script_dir, d))
            ]
            ts_folders.sort(reverse=True)

            runs = []
            for ts_name in ts_folders:
                ts_path = os.path.join(script_dir, ts_name)
                image_count = len([
                    f for f in os.listdir(ts_path)
                    if os.path.isfile(os.path.join(ts_path, f)) and f.lower().endswith(VALID_IMAGE_EXTENSIONS)
                ])
                runs.append({
                    "timestamp": ts_name,
                    "image_count": image_count
                })

            return JsonResponse({
                "success": True,
                "script": script,
                "runs": runs
            }, status=200)

        # ---------------------------------------------------------
        # Case 2: Script + timestamp provided -> return images list
        # ---------------------------------------------------------
        timestamp = timestamp.strip()
        if ".." in timestamp or timestamp.startswith("/") or timestamp.startswith("\\"):
            return JsonResponse({"success": False, "error": "Invalid timestamp parameter."}, status=400)

        timestamp_dir = os.path.join(script_dir, timestamp)
        if not os.path.exists(timestamp_dir) or not os.path.isdir(timestamp_dir):
            return JsonResponse({"success": False, "error": f"Timestamp folder '{timestamp}' not found."}, status=404)

        limit_val, error_msg = _parse_image_count(request)
        if error_msg:
            return JsonResponse({"success": False, "error": error_msg}, status=400)

        image_files = _get_sorted_image_files(timestamp_dir)
        images_list = _build_image_list(
            request=request, 
            script_name=script, 
            timestamp_name=timestamp, 
            image_files=image_files, 
            limit=limit_val
        )

        return JsonResponse({
            "success": True,
            "script": script,
            "timestamp": timestamp,
            "total_images": len(image_files),
            "returned_images": len(images_list),
            "images": images_list
        }, status=200)

    except Exception as e:
        import traceback
        traceback.print_exc()
        return JsonResponse({
            "success": False,
            "error": str(e)
        }, status=500)


VALID_IMAGE_EXTENSIONS = ('.png', '.jpg', '.jpeg', '.gif', '.webp', '.bmp')

def _parse_image_count(request):
    """Parses image_count (or limit) from request, returning (value, error_message)."""
    val_param = request.query_params.get('image_count') or request.GET.get('image_count')
    if val_param is None or str(val_param).strip() == "":
        val_param = request.query_params.get('limit') or request.GET.get('limit')
        
    if val_param is None or str(val_param).strip() == "":
        return None, None
        
    try:
        val = int(str(val_param).strip())
        if val <= 0:
            return None, "Query parameter 'image_count' (or 'limit') must be a positive integer."
        return val, None
    except (ValueError, TypeError):
        return None, "Query parameter 'image_count' (or 'limit') must be a valid integer."

def _get_sorted_image_files(directory):
    """Returns a list of valid image filenames in a directory, sorted newest first."""
    if not os.path.exists(directory) or not os.path.isdir(directory):
        return []
        
    image_files = [
        f for f in os.listdir(directory)
        if os.path.isfile(os.path.join(directory, f)) and f.lower().endswith(VALID_IMAGE_EXTENSIONS)
    ]
    
    import re
    def _image_sort_key(fname):
        fp = os.path.join(directory, fname)
        try:
            mtime = os.path.getmtime(fp)
        except Exception:
            mtime = 0
        nums = re.findall(r'\d+', fname)
        num_val = int(nums[-1]) if nums else 0
        return (mtime, num_val, fname)
        
    image_files.sort(key=_image_sort_key, reverse=True)
    return image_files

def _build_image_list(request, script_name, timestamp_name, image_files, limit=None):
    """Builds a list of dictionaries containing image names and absolute URLs, up to a limit."""
    if limit is not None:
        image_files = image_files[:limit]
        
    images_list = []
    for fname in image_files:
        relative_url = f"/api/screenshots/?script={script_name}&timestamp={timestamp_name}&file={fname}"
        images_list.append({
            "name": fname,
            "image_url": f'{django_url}{relative_url}'
        })
    return images_list


def _get_pytest_screenshot_path():
    """
    Reads PYTEST_SCREENSHOT_PATH from .env at the project root (or environment variables as fallback).
    Normalizes path slashes for Windows.
    """
    from django.conf import settings as django_settings
    project_root = str(django_settings.BASE_DIR)
    env_file = os.path.join(project_root, ".env")
    path = None

    if os.path.exists(env_file):
        try:
            from dotenv import load_dotenv
            load_dotenv(env_file, override=True)
            path = os.getenv("PYTEST_SCREENSHOT_PATH")
        except ImportError:
            pass

        if not path or not path.strip():
            try:
                with open(env_file, "r", encoding="utf-8") as f:
                    for line in f:
                        line = line.strip()
                        if line and not line.startswith("#") and "=" in line:
                            k, v = line.split("=", 1)
                            if k.strip() == "PYTEST_SCREENSHOT_PATH":
                                path = v.strip().strip("'").strip('"')
                                break
            except Exception:
                pass

    # Fallback to process environment variable if .env did not specify it
    if not path or not path.strip():
        path = os.getenv("PYTEST_SCREENSHOT_PATH")

    if path and path.strip():
        cleaned_path = path.strip().strip("'").strip('"')
        normalized_path = os.path.normpath(cleaned_path)
        return normalized_path

    return None


@api_view(['POST'])
def create_applicant_call_log(request):
    try:
        call_status = request.data.get('call_status')
        applicant_id = request.data.get('applicant_id')
        call_datetime = request.data.get('call_datetime')
        created_by = request.data.get('created_by')
        call_notes = request.data.get('call_notes')
        company_id = request.data.get('company_id')
        audio_file = request.FILES.get('audio_file') if 'audio_file' in request.FILES else ''
        binary_data = False
        datas_fname = ''
        if audio_file:
            binary_data = base64.b64encode(audio_file.read()).decode('ascii')
            datas_fname = audio_file.name

        required_fields = {
            "call_status": call_status,
            "applicant_id": applicant_id,
            "company_id": company_id,
            "created_by": created_by,
        }

        for field, value in required_fields.items():
            if not value:
                return Response({
                    "status": False,
                    "message": f"{field} is required"
                }, status=status.HTTP_400_BAD_REQUEST)

        if call_status == "Answered":
            required_answered_fields = {
                "call_datetime": call_datetime,
                "call_notes": call_notes,
            }

            for field, value in required_answered_fields.items():
                if not value:
                    return Response({
                        "status": False,
                        "message": f"{field} is required for Answered status"
                    }, status=status.HTTP_400_BAD_REQUEST)

        query = """
            INSERT INTO applicant_call_logs(call_status,applicant_id,call_datetime,call_notes,
                created_by,company_id, create_uid,create_date,write_uid,write_date,audio_file,audio_filename)
            VALUES(%s, %s, %s,%s,%s, %s,%s,NOW(),%s,NOW(),%s,%s) RETURNING id"""
        call_datetime = datetime.strptime(
            call_datetime,
            "%Y-%m-%d %H:%M:%S"
        )
        finaldatetime = call_datetime - timedelta(hours=5, minutes=30)
        with connection.cursor() as cursor:
            cursor.execute(query,[call_status,applicant_id,
                    finaldatetime if finaldatetime else None,
                    call_notes if call_status == "Answered" and call_notes else None,
                    created_by,company_id,created_by,created_by,binary_data if binary_data else None,datas_fname if datas_fname else None ])

            log_id = cursor.fetchone()[0]
        return Response({
            "status": True,
            "message": "Call log created successfully",
            "id": log_id
        })
    except Exception as e:
        return Response({
            "status": False,
            "message": str(e)
        }, status=status.HTTP_500_INTERNAL_SERVER_ERROR)


@api_view(['GET'])
def get_call_logs_by_applicant(request):
    applicant_id = request.GET.get('applicant_id')
    with connection.cursor() as cursor:
        query = """SELECT
                id,
                call_status,
                applicant_id,
                call_datetime + INTERVAL '5 hours 30 minutes' AS call_datetime,
                call_notes,
                created_by,
                company_id,
                audio_file,
                audio_filename
            FROM applicant_call_logs
            WHERE applicant_id = %s
            ORDER BY call_datetime DESC;"""
        cursor.execute(query,[applicant_id])
        logs = []
        columns = [column[0] for column in cursor.description]
        for row in cursor.fetchall():

            data = dict(zip(columns, row))

            if data.get("audio_file"):

                audio_data = data["audio_file"]

                # PostgreSQL bytea returns memoryview
                if isinstance(audio_data, memoryview):
                    audio_data = audio_data.tobytes()

                # Convert bytes -> string
                if isinstance(audio_data, bytes):
                    audio_data = audio_data.decode("utf-8")
                
                filename = data.get("audio_filename", "")

                if filename.endswith(".wav"):
                    mime = "audio/wav"
                elif filename.endswith(".mp3"):
                    mime = "audio/mpeg"
                elif filename.endswith(".webm"):
                    mime = "audio/webm"
                else:
                    mime = "audio/mpeg"

                data["audio_file"] = (
                    f"data:{mime};base64,"
                    + audio_data
                )
                

            logs.append(data)
        return Response(logs)


@api_view(['POST'])
def store_subscribed_details(request):
    try:

        user_id = request.data.get("user_id")
        plan_id = request.data.get("plan_id")
        payment_status = request.data.get("payment_status", "pending")

        vals = {
            "user_id": user_id if user_id else '',
            "plan_id": plan_id if plan_id else '',
            "subscription_date": str(datetime.now().date()),
            "payment_status": payment_status,
        }

        common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")

        uid = common.authenticate(
            odoo_db,
            odoo_username,
            odoo_password,
            {}
        )

        if not uid:
            return Response({
                "status": False,
                "message": "Odoo Authentication Failed"
            })

        models = xmlrpc.client.ServerProxy(
            f"{odoo_url}/xmlrpc/2/object"
        )
        print(vals)
        subscription_id = models.execute_kw(
            odoo_db,
            uid,
            odoo_password,
            'subscribed.details',
            'create',
            [vals]
        )
        print(subscription_id)

        return Response({
            "status": True,
            "message": "Subscription created successfully.",
            "subscription_id": subscription_id
        })

    except Exception as e:
        return Response({
            "status": False,
            "message": str(e)
        })

@api_view(['GET'])
def get_my_subscription(request):
    try:
        user_id = request.GET.get("user_id")

        if not user_id:
            return Response({
                "status": False,
                "message": "User ID is required."
            })

        with connection.cursor() as cursor:
            query = """SELECT us.id,us.user_id,rp.name AS user_name,us.plan_id,sp.name AS plan_name,sp.plan_type,
                        us.subscription_date,us.expiry_date,us.job_credits,us.database_credits,
                        us.used_job_credits,us.used_database_credits,us.balance_job_credits,
                        us.balance_database_credits,us.payment_amount,us.payment_status,
                        CASE
                            WHEN us.expiry_date < CURRENT_DATE THEN 'Expired'
                            ELSE 'Active'
                        END AS subscription_state
                    FROM subscribed_details us LEFT JOIN res_users ru ON ru.id = us.user_id
                    LEFT JOIN subscription_plan sp ON sp.id = us.plan_id
                    LEFT JOIN res_partner rp ON rp.id = ru.partner_id
                    WHERE us.user_id = %s 
                    ORDER BY us.id DESC; """
            cursor.execute(query,[user_id])
            columns = [column[0] for column in cursor.description]
            mycheck = [dict(zip(columns, row)) for row in cursor.fetchall()]
            return Response({
                "status": True,
                "data": mycheck
            })

    except Exception as e:
        return Response({
            "status": False,
            "message": str(e)
        })


@api_view(["POST"])
def upload_interview_video(request):

    try:
        video = request.FILES.get("video")
        applicant_id = request.data.get("applicant_id")
        job_id = request.data.get("job_id")

        if not video:
            return Response({
                "success": False,
                "message": "Video is required"
            }, status=400)

        if not applicant_id:
            return Response({
                "success": False,
                "message": "Applicant ID is required"
            }, status=400)

        if not job_id:
            return Response({
                "success": False,
                "message": "Job ID is required"
            }, status=400)

        allowed_types = [
            "video/webm",
            "video/mp4",
        ]

        if video.content_type not in allowed_types:
            return Response({
                "success": False,
                "message": "Only WEBM and MP4 videos are allowed"
            }, status=400)

        max_size = 100 * 1024 * 1024
        if video.size > max_size:
            return Response({
                "success": False,
                "message": "Video cannot exceed 100 MB"
            }, status=400)

        video_data = video.read()

        video_base64 = base64.b64encode(video_data).decode("utf-8")

        common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")

        uid = common.authenticate(odoo_db,odoo_username,odoo_password,{})

        if not uid:
            return Response({
                "status": False,
                "message": "Odoo Authentication Failed"
            })

        models = xmlrpc.client.ServerProxy(
            f"{odoo_url}/xmlrpc/2/object"
        )

        applicant = models.execute_kw(odoo_db,uid,odoo_password,
            "hr.applicant","search_read",
            [[
                ["id", "=", int(applicant_id)]
            ]],
            {
                "fields": ["id","name"],
                "limit": 1
            }
        )
        if not applicant:
            return Response({
                "success": False,
                "message": "Applicant not found"
            }, status=404)


        video_id = models.execute_kw(odoo_db,uid,odoo_password,
            "hr.interview.video","create",
            [{
                "name": video.name,
                "applicant_id": int(applicant_id),
                "job_id": int(job_id),
                "video": video_base64,
                "video_filename": video.name,
            }]
        )
        sessions = LiveSessionJobs.objects.filter(livesession__applicant_id=applicant_id,job_id=job_id)
        for session in sessions:
            session.meet_status = "ended"
            session.save(update_fields=["meet_status"])

        return Response({
            "success": True,
            "message":"Interview video uploaded successfully",
            "video_id":video_id
        })

    except Exception as e:
        print("Interview video upload error:", str(e))

        return Response({
            "success": False,
            "message":"Failed to upload interview video",
            "error":str(e)
        }, status=500)



from pypdf import PdfReader
from io import BytesIO
from google import genai


def get_odoo_connection():

    common = xmlrpc.client.ServerProxy(
        f"{odoo_url}/xmlrpc/2/common"
    )

    uid = common.authenticate(
        odoo_db,odoo_username,odoo_password,{})

    if not uid:
        raise Exception(
            "Odoo authentication failed"
        )

    models = xmlrpc.client.ServerProxy(
        f"{odoo_url}/xmlrpc/2/object"
    )

    return uid, models

def get_all_jobs(job_id):

    uid, models = get_odoo_connection()

    jobs = models.execute_kw(odoo_db,uid,odoo_password,
        "hr.job","search_read",
        [
            [
                ["state", "=", 'recruit'],['id','=',job_id]
            ],
        ],
        {
            "fields": [
                "id",
                "name",
                "job_skill_ids",
                "job_role_id",'description','age_limit','work_location','gender','qualification','salary','experience_required'
            ]
        }
    )

    return jobs

def get_resume_job_score(resume_text, job, ai="groq"):

    job_title = job.get("name") or ""
    job_description = job.get("description") or ""
    job_qualifications = job.get("qualification") or ""
    job_experience = job.get("experience_required") or ""
    job_skills = job.get("job_skill_ids") or []
    job_gender = job.get("gender") or []
    job_age_limit = job.get("age_limit") or []

    skills = []

    if job_skills:
        uid, models = get_odoo_connection()
        skills = models.execute_kw(
            odoo_db,
            uid,
            odoo_password,
            "job_seeker_skill_master",
            "search_read",
            [[["id", "in", job_skills]]],
            {
                "fields": ["id", "name"]
            }
        )

    job_skills_text = ", ".join(
        skill["name"]
        for skill in skills)

    prompt = f"""
You are a recruitment resume matching system.

Compare the candidate resume ONLY against the job requirements.

Do not assume or invent information.

CANDIDATE RESUME:
{resume_text}

JOB:
Title: {job_title}
Description: {job_description}
Required Skills: {job_skills_text}
Required Qualification: {job_qualifications}
Required Experience: {job_experience}
Age Limit: {job_age_limit}
Gender Requirement: {job_gender}

========================================
SCORING
========================================

Skills = maximum 30
Experience = maximum 25
Age = maximum 15
Gender = maximum 10
Qualification = maximum 10
Keywords = maximum 10

Total = Skills + Experience + Age + Gender + Qualification + Keywords

========================================
RULES
========================================

SKILLS:
- Only count skills explicitly present in the resume.
- Missing skills must not receive points.
- Do not infer skills from unrelated technologies.

EXPERIENCE:
- Compare the candidate's explicitly stated experience
  against the required experience.
- Do not assume experience if it is not mentioned.
- If the candidate partially meets the experience requirement,
  give a proportional score.

AGE:
- Only evaluate age if the candidate's date of birth or age
  is explicitly available in the resume.
- Compare it with the job's age limit.
- Do not assume the candidate's age.
- If age is not available, give 0 for age_score.

GENDER:
- Only evaluate gender if it is explicitly available
  in the candidate information.
- Compare it with the job requirement.
- If the job has no gender requirement, give the full
  gender score.
- If gender is not available and the job requires a
  specific gender, give 0 for gender_score.

QUALIFICATION:
- Only count qualifications explicitly mentioned in the resume.
- Missing qualifications must not receive points.

KEYWORDS:
- Compare relevant job-related technologies, tools,
  skills and domain terms explicitly present in the resume.
- Do not infer unrelated keywords.

IMPORTANT:
- Do not use salary to increase or decrease the score.
- Do not invent candidate information.
- Keep the reason very short.

========================================
OUTPUT
========================================

Return ONLY valid JSON.

Use exactly this structure:

{{
    "match_percentage": 0,

    "skills_score": 0,
    "experience_score": 0,
    "age_score": 0,
    "gender_score": 0,
    "qualification_score": 0,
    "keyword_score": 0,

    "matched_skills": [],
    "missing_skills": [],

    "matched_experience": "",
    "missing_experience": "",

    "candidate_age": "",
    "age_requirement": "",
    "age_eligible": false,

    "candidate_gender": "",
    "gender_requirement": "",
    "gender_eligible": false,

    "matched_qualifications": [],
    "missing_qualifications": [],

    "reason": ""
}}

========================================
MAXIMUM SCORES
========================================

skills_score <= 30
experience_score <= 25
age_score <= 15
gender_score <= 10
qualification_score <= 10
keyword_score <= 10

match_percentage MUST equal:

skills_score
+ experience_score
+ age_score
+ gender_score
+ qualification_score
+ keyword_score

reason must be no more than 2 short sentences.
"""

    if ai == "gemini":

        client = genai.Client(
            api_key=settings.GEMINI_API_KEY
        )

        response = client.models.generate_content(
            model="gemini-3.6-flash",
            contents=prompt,
            config={
                "temperature": 0,
                "response_mime_type": "application/json",
            }
        )

        return json.loads(response.text)

    else:

        client = Groq(
            api_key=settings.GROQ_API_KEY
        )

        response = client.chat.completions.create(
            model=GROQ_MODEL,

            messages=[
                {
                    "role": "system",
                    "content": "You are an expert recruitment AI. Return only valid JSON."
                },
                {
                    "role": "user",
                    "content": prompt
                }
            ],

            temperature=0,

            max_tokens=3000,

            response_format={ "type": "json_object"}

        )

        result_text = response.choices[0].message.content

        return json.loads(result_text)

def extract_resume_from_url(resume_url):

    response = requests.get(
        resume_url,
        timeout=30
    )

    response.raise_for_status()

    content_type = (
        response.headers
        .get("Content-Type", "")
        .lower()
    )

    if (
        "pdf" not in content_type
        and not resume_url.lower().endswith(".pdf")
    ):
        raise Exception(
            "Resume URL must point to a PDF file"
        )

    pdf_file = io.BytesIO(
        response.content
    )

    reader = PdfReader(
        pdf_file
    )

    pages = []

    for page in reader.pages:

        text = page.extract_text()

        if text:
            pages.append(text)

    resume_text = "\n".join(
        pages
    )

    if not resume_text.strip():

        raise Exception(
            "Could not extract text from PDF"
        )

    return resume_text

from docx import Document
def extract_attachment_text(file_data, mimetype):

    if not file_data:
        return ""

    if isinstance(file_data, str):
        file_data = file_data.encode("ascii")
    elif isinstance(file_data, memoryview):
        file_data = file_data.tobytes()

    elif isinstance(file_data, bytearray):
        file_data = bytes(file_data)

    # -----------------------------------
    # PDF
    # -----------------------------------

    if mimetype == "application/pdf":

        # Odoo db_datas is often base64 encoded
        try:

            # If it is already a real PDF, don't decode
            if file_data.startswith(b"%PDF"):
                pdf_data = file_data

            else:
                pdf_data = base64.b64decode(file_data)

        except Exception as e:

            raise Exception(
                f"Failed to decode PDF data: {str(e)}"
            )

        # Verify PDF
        if not pdf_data.startswith(b"%PDF"):

            raise Exception(
                f"Invalid PDF data. Header: {pdf_data[:20]}"
            )

        try:

            reader = PdfReader(
                BytesIO(pdf_data)
            )

            pages = []

            for page in reader.pages:

                text = page.extract_text()

                if text:
                    pages.append(text)

            resume_text = "\n".join(pages).strip()

            return resume_text

        except Exception as e:

            raise Exception(
                f"PDF extraction failed: {str(e)}"
            )

    # -----------------------------------
    # DOCX
    # -----------------------------------

    elif mimetype == (
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    ):

        # DOCX may also be base64 encoded
        try:

            if file_data[:2] == b"PK":
                docx_data = file_data
            else:
                docx_data = base64.b64decode(file_data)

        except Exception as e:

            raise Exception(
                f"Failed to decode DOCX: {str(e)}"
            )

        document = Document(
            BytesIO(docx_data)
        )

        return "\n".join(
            p.text
            for p in document.paragraphs
            if p.text.strip()
        ).strip()

    # -----------------------------------
    # TXT
    # -----------------------------------

    elif mimetype == "text/plain":

        try:

            return file_data.decode(
                "utf-8",
                errors="ignore"
            ).strip()

        except Exception:
            return ""

    return ""

def calculate_resume_job_score(applicant_id, job_id):
    # --------------------------------
    # Validate IDs
    # --------------------------------
    if not applicant_id or not job_id:
        raise ValueError("applicant_id and job_id are required")

    # --------------------------------
    # Get resume attachment
    # --------------------------------
    with connection.cursor() as cursor:
        cursor.execute("""
            SELECT id, res_id, name, mimetype
            FROM ir_attachment
            WHERE res_id = %s
              AND res_model = 'hr.applicant'
              AND name ILIKE %s
            ORDER BY id DESC
            LIMIT 1
        """, [applicant_id, '%original%'])

        row = cursor.fetchone()

    if not row:
        raise ValueError("Resume not found")

    attachment_id, res_id, attachment_name, mimetype = row

    # --------------------------------
    # Connect Odoo
    # --------------------------------
    uid, models = get_odoo_connection()

    # --------------------------------
    # Get attachment data
    # --------------------------------
    attachment = models.execute_kw(
        odoo_db,
        uid,
        odoo_password,
        "ir.attachment",
        "read",
        [[attachment_id]],
        {
            "fields": [
                "id",
                "name",
                "datas",
                "mimetype",
                "file_size"
            ]
        }
    )

    if not attachment:
        raise ValueError("Attachment not found in Odoo")

    attachment = attachment[0]

    file_data = attachment.get("datas")
    mimetype = attachment.get("mimetype")

    if not file_data:
        raise ValueError("Resume file data is empty")

    # --------------------------------
    # Extract resume text
    # --------------------------------
    resume_text = extract_attachment_text(
        file_data,
        mimetype
    )

    if not resume_text or not resume_text.strip():
        raise ValueError(
            "Could not extract text from resume"
        )

    # --------------------------------
    # Get specific job
    # --------------------------------
    jobs = get_all_jobs(job_id)

    if not jobs:
        raise ValueError(
            "Job not found"
        )

    # Since job_id is passed, normally this
    # should contain only one job.
    job = jobs[0]

    # --------------------------------
    # Calculate score
    # --------------------------------
    try:
        score = get_resume_job_score(
            resume_text,
            job,
            ai="groq"
        )

    except Exception as groq_error:

        print("Groq failed:", str(groq_error))

        try:
            score = get_resume_job_score(
                resume_text,
                job,
                ai="gemini"
            )

        except Exception as gemini_error:

            print("Gemini failed:", str(gemini_error))

            raise Exception(
                "Both Groq and Gemini failed. "
                f"Groq: {groq_error}; "
                f"Gemini: {gemini_error}"
            )

    # --------------------------------
    # Return reusable result
    # --------------------------------
    return {
        "applicant_id": int(applicant_id),
        "job_id": job.get("id"),
        "job_title": job.get("name"),
        "score_details": score
    }

@api_view(["GET"])
def ResumeJobMatchAPIView(request):

    applicant_id = request.GET.get("applicant_id")
    job_id = request.GET.get("job_id")

    if not applicant_id or not job_id:
        return Response({
            "success": False,
            "message": "applicant_id and job_id are required"
        }, status=400)

    try:

        result = calculate_resume_job_score(
            applicant_id,
            job_id
        )
        score_details = result["score_details"] if result["score_details"] else None
        match_percentage = score_details["match_percentage"] if score_details else None
        with connection.cursor() as cursor:
            cursor.execute("""UPDATE applied_jobs SET match_resp = %s,
                match_score = %s WHERE applicant_id = %s AND job_id = %s """, [
                str(score_details),match_percentage,applicant_id,job_id])
        return Response({
            "success": True,
            "data": result
        })

    except Exception as e:

        return Response({
            "success": False,
            "message": str(e)
        }, status=500)


@api_view(["GET"])
def get_countries(request):
    with connection.cursor() as cursor:
        cursor.execute("""
            SELECT
                id,
                name,
                code
            FROM res_country
            WHERE UPPER(code) != 'IN'
            ORDER BY id 
        """)

        rows = cursor.fetchall()

        countries = [
            {
                "id": row[0],
                "name": row[1],
                "code": row[2],
            }
            for row in rows
        ]

    return JsonResponse({
        "status": "success",
        "data": countries
    })

def check_advertisement_tables_exist():
    create_table_sql = """
    CREATE TABLE IF NOT EXISTS advertisement_position (
        id SERIAL PRIMARY KEY,
        name VARCHAR(100) NOT NULL,
        create_uid INTEGER,
        create_date TIMESTAMP WITHOUT TIME ZONE NOT NULL DEFAULT (NOW() AT TIME ZONE 'UTC'),
        write_uid INTEGER,
        write_date TIMESTAMP WITHOUT TIME ZONE NOT NULL DEFAULT (NOW() AT TIME ZONE 'UTC')
    );
 
    CREATE UNIQUE INDEX IF NOT EXISTS idx_advertisement_position_name_lower
    ON advertisement_position (LOWER(name));
 
    CREATE TABLE IF NOT EXISTS advertisement (
        id SERIAL PRIMARY KEY,
        position_id INTEGER NOT NULL REFERENCES advertisement_position(id),
        user_id INTEGER NOT NULL,
        image BYTEA NOT NULL,
        image_name VARCHAR(255) NOT NULL,
        start_date DATE NOT NULL,
        end_date DATE NOT NULL,
        status VARCHAR(20) NOT NULL DEFAULT 'pending',
        remarks TEXT,
        create_uid INTEGER,
        create_date TIMESTAMP WITHOUT TIME ZONE NOT NULL DEFAULT (NOW() AT TIME ZONE 'UTC'),
        write_uid INTEGER,
        write_date TIMESTAMP WITHOUT TIME ZONE NOT NULL DEFAULT (NOW() AT TIME ZONE 'UTC')
    );
 
    CREATE INDEX IF NOT EXISTS idx_advertisement_user_id ON advertisement (user_id);
    CREATE INDEX IF NOT EXISTS idx_advertisement_status ON advertisement (status);
    """
    with connection.cursor() as cursor:
        cursor.execute(create_table_sql)

@api_view(['GET'])
def get_advertisement_positions(request):
    try:
        check_advertisement_tables_exist()
        with connection.cursor() as cursor:
            cursor.execute('''select id, name from advertisement_position order by id asc''')
            columns = [column[0] for column in cursor.description]
            mycheck = [dict(zip(columns, row)) for row in cursor.fetchall()]
            return JsonResponse(mycheck, safe=False)
    except Exception as e:
        return JsonResponse({"status": "failure", "message": str(e)}, status=500)

@api_view(["POST"])
def create_advertisement_position(request):
    try:
        user_id = request.data.get("user_id")
        name = " ".join(str(request.data.get("name") or "").split())

        if not user_id:
            return Response({"success": False, "message": "User ID is required"}, status=400)

        if not name:
            return Response({"success": False, "message": "Position name is required"}, status=400)

        with connection.cursor() as cursor:
            cursor.execute('''select id from advertisement_position where lower(name) = lower(%s) limit 1''', [name])
            if cursor.fetchone():
                return Response({"success": False, "message": "Advertisement position already exists"}, status=400)

            now = timezone.now()
            cursor.execute('''
                insert into advertisement_position
                (name, create_uid, create_date, write_uid, write_date)
                values (%s, %s, %s, %s, %s) returning id
            ''', [name, user_id, now, user_id, now])
            position_id = cursor.fetchone()[0]

        return Response({
            "success": True,
            "message": "Advertisement position created successfully",
            "position_id": position_id
        }, status=201)

    except Exception as e:
        return Response({"success": False, "message": "Failed to create advertisement position", "error": str(e)}, status=500)

@api_view(["POST"])
def update_advertisement_status(request):
    try:
        user_id = request.data.get("user_id")
        ad_id = request.data.get("ad_id")
        status = str(request.data.get("status") or "").strip().lower()
        remarks = str(request.data.get("remarks") or "").strip() or None

        if not user_id:
            return Response({"success": False, "message": "User ID is required"}, status=400)

        if not ad_id:
            return Response({"success": False, "message": "Advertisement ID is required"}, status=400)

        if status not in ("approved", "rejected"):
            return Response({"success": False, "message": "Status must be approved or rejected"}, status=400)

        with connection.cursor() as cursor:
            cursor.execute('''
                update advertisement
                set status = %s, remarks = coalesce(%s, remarks), write_uid = %s, write_date = %s
                where id = %s
                returning id, status, remarks
            ''', [status, remarks, user_id, timezone.now(), ad_id])
            row = cursor.fetchone()

            if not row:
                return Response({"success": False, "message": "Advertisement not found"}, status=404)

        return Response({
            "success": True,
            "message": f"Advertisement {status} successfully",
            "data": {"id": row[0], "status": row[1], "remarks": row[2]}
        })

    except Exception as e:
        return Response({"success": False, "message": "Failed to update advertisement status", "error": str(e)}, status=500) 

@api_view(["GET"])
def get_advertisements(request):
    try:
        user_id = request.GET.get("user_id")
        status = (request.GET.get("status") or "").strip().lower()

        if status and status not in ("pending", "approved", "rejected"):
            return Response({"success": False, "message": "Status must be pending, approved or rejected"}, status=400)

        where, params = [], []
        if user_id:
            where.append("a.user_id = %s")
            params.append(user_id)
        if status:
            where.append("a.status = %s")
            params.append(status)

        query = '''
            select a.id, a.position_id, p.name as position_name, a.image_name,
                   a.start_date, a.end_date, a.user_id, rp.name as user_name,
                   a.status, a.remarks
            from advertisement a
            left join advertisement_position p on p.id = a.position_id
            left join res_users ru on ru.id = a.user_id
            left join res_partner rp on rp.id = ru.partner_id
        '''
        if where:
            query += " where " + " and ".join(where)
        query += " order by a.id desc"

        with connection.cursor() as cursor:
            cursor.execute(query, params)
            columns = [column[0] for column in cursor.description]
            data = [dict(zip(columns, row)) for row in cursor.fetchall()]

        for rec in data:
            rec["start_date"] = str(rec["start_date"])
            rec["end_date"] = str(rec["end_date"])
            rec["url"] = f'{django_url}/view/advertisement?ad_id={rec["id"]}'

        return Response({"success": True, "total": len(data), "data": data})

    except Exception as e:
        return Response({"success": False, "message": "Failed to fetch advertisements", "error": str(e)}, status=500)


@api_view(["GET"])
def view_advertisement(request):
    try:
        ad_id = request.GET.get("ad_id")
        if not ad_id:
            return Response({"success": False, "message": "Advertisement ID is required"}, status=400)

        with connection.cursor() as cursor:
            cursor.execute('''select image, image_name from advertisement where id = %s''', [ad_id])
            row = cursor.fetchone()

        if not row or not row[0]:
            return Response({"success": False, "message": "Image not found"}, status=404)

        image = row[0]
        image = base64.b64decode(image) if isinstance(image, str) else bytes(image)

        mime = mimetypes.guess_type(row[1] or "")[0] or "image/jpeg"
        return HttpResponse(image, content_type=mime)

    except Exception as e:
        return Response({"success": False, "message": "Failed to view advertisement", "error": str(e)}, status=500)

@api_view(["POST"])
def create_advertisement(request):
    try:
        user_id = request.data.get("user_id")
        position_id = request.data.get("position_id")
        start_date = request.data.get("start_date")
        end_date = request.data.get("end_date")
        image = request.FILES.get("image")

        if not user_id:
            return Response({"success": False, "message": "User ID is required"}, status=400)

        if not position_id:
            return Response({"success": False, "message": "Position ID is required"}, status=400)

        if not image:
            return Response({"success": False, "message": "Image is required"}, status=400)

        if not start_date or not end_date:
            return Response({"success": False, "message": "Start date and end date are required"}, status=400)

        with connection.cursor() as cursor:
            cursor.execute('''select id from advertisement_position where id = %s''', [position_id])
            if not cursor.fetchone():
                return Response({"success": False, "message": "Advertisement position not found"}, status=404)

            now = timezone.now()
            cursor.execute('''
                insert into advertisement
                (position_id, image, image_name, start_date, end_date, user_id, status,
                 create_uid, create_date, write_uid, write_date)
                values (%s, %s, %s, %s, %s, %s, 'pending', %s, %s, %s, %s) returning id
            ''', [position_id, image.read(), image.name, start_date, end_date, user_id,
                  user_id, now, user_id, now])
            ad_id = cursor.fetchone()[0]

        return Response({
            "success": True,
            "message": "Advertisement submitted successfully",
            "advertisement_id": ad_id
        }, status=201)

    except Exception as e:
        return Response({"success": False, "message": "Failed to create advertisement", "error": str(e)}, status=500)               
    



@api_view(["POST"])
def initiate_payu_payment(request):
    # Demo only: replace with a server-side order lookup.
    try:
        amount = Decimal(str(request.data.get("amount", "")))
        if not amount.is_finite() or amount <= 0:
            raise InvalidOperation
        formatted_amount = amount.quantize(Decimal("0.01"))
        if amount != formatted_amount:
            raise InvalidOperation
    except (InvalidOperation, TypeError, ValueError):
        return Response(
            {"error": "A valid positive amount with at most two decimal places is required"},
            status=status.HTTP_400_BAD_REQUEST,
        )

    firstname = str(request.data.get("firstname", "")).strip()
    email = str(request.data.get("email", "")).strip()
    phone = str(request.data.get("phone", "")).strip()

    if not firstname or not email or not phone:
        return Response(
            {"error": "Name, email, and phone are required"},
            status=status.HTTP_400_BAD_REQUEST,
        )

    txnid = uuid.uuid4().hex[:20]
    productinfo = request.data.get("productinfo", 'Homepage Purchase')

    udf1 = udf2 = udf3 = udf4 = udf5 = ""

    data = {
        "key": settings.PAYU_KEY,
        "txnid": txnid,
        "amount": format(formatted_amount, ".2f"),
        "productinfo": productinfo,
        "firstname": firstname,
        "email": email,
        "phone": phone,
        "surl": f"{django_url}/api/payu/success/",
        "furl": f"{django_url}/api/payu/failure/",
        "udf1": "",
        "udf2": "",
        "udf3": "",
        "udf4": "",
        "udf5": "",
    }

    data["hash"] = generate_payment_hash(data)

    return Response({"payment_data": data})


def generate_payment_hash(data):
    fields = [
        data["key"],
        data["txnid"],
        str(data["amount"]),
        data["productinfo"],
        data["firstname"],
        data["email"],
        data.get("udf1", ""),
        data.get("udf2", ""),
        data.get("udf3", ""),
        data.get("udf4", ""),
        data.get("udf5", ""),
        "", "", "", "", "",
        settings.PAYU_SALT,
    ]

    hash_string = "|".join(
        str(value) for value in fields
    )

    return hashlib.sha512(
        hash_string.encode("utf-8")
    ).hexdigest()


class PayUApiError(Exception):
    pass


def _payu_postservice_hash(command, var1):
    hash_string = "|".join(
        (settings.PAYU_KEY, command, var1, settings.PAYU_SALT)
    )
    return hashlib.sha512(hash_string.encode("utf-8")).hexdigest()


def _call_payu_postservice(data):
    try:
        response = requests.post(
            settings.PAYU_POSTSERVICE_URL,
            data=data,
            timeout=20,
        )
        print(response)
        response.raise_for_status()
    except requests.RequestException as exc:
        raise PayUApiError("PayU API request failed") from exc

    try:
        payload = response.json()
    except ValueError as exc:
        raise PayUApiError("PayU returned an invalid response") from exc

    if not isinstance(payload, dict):
        raise PayUApiError("PayU returned an invalid response")
    return payload


@api_view(["GET"])
@permission_classes([IsAdminUser])
def payu_transactions(request):
    start_date = request.query_params.get("start_date", "").strip()
    end_date = request.query_params.get("end_date", "").strip()

    try:
        parsed_start = dt.datetime.strptime(start_date, "%Y-%m-%d").date()
        parsed_end = dt.datetime.strptime(end_date, "%Y-%m-%d").date()
    except ValueError:
        return Response(
            {"error": "start_date and end_date must use YYYY-MM-DD format"},
            status=status.HTTP_400_BAD_REQUEST,
        )

    if parsed_start > parsed_end:
        return Response(
            {"error": "start_date must be on or before end_date"},
            status=status.HTTP_400_BAD_REQUEST,
        )

    try:
        page = int(request.query_params.get("page", "1"))
        if page < 1:
            raise ValueError
    except (TypeError, ValueError):
        return Response(
            {"error": "page must be a positive integer"},
            status=status.HTTP_400_BAD_REQUEST,
        )

    command = "get_Transaction_Details"
    data = {
        "key": settings.PAYU_KEY,
        "command": command,
        "var1": start_date,
        "var2": end_date,
        "hash": _payu_postservice_hash(command, start_date),
    }
    if page > 1:
        data["var3"] = str(page)

    try:
        payu_response = _call_payu_postservice(data)
    except PayUApiError as exc:
        return Response(
            {"error": str(exc)},
            status=status.HTTP_502_BAD_GATEWAY,
        )

    if str(payu_response.get("status")) != "1":
        return Response(
            {
                "error": payu_response.get("msg", "PayU could not fetch transactions"),
                "transactions": [],
            },
            status=status.HTTP_502_BAD_GATEWAY,
        )

    transactions = payu_response.get(
        "Transaction_details",
        payu_response.get("transaction_details", []),
    )
    if not isinstance(transactions, list):
        return Response(
            {"error": "PayU returned an invalid transaction list"},
            status=status.HTTP_502_BAD_GATEWAY,
        )

    return Response(
        {
            "transactions": transactions,
            "page": page,
            "message": payu_response.get("msg", ""),
        }
    )


@api_view(["POST"])
@permission_classes([IsAdminUser])
def payu_refund(request):
    raw_payu_id = (
        request.data.get("mihpayid")
        or request.data.get("mihpayupid")
        or request.data.get("payu_id")
    )
    raw_refund_token = request.data.get("refund_token")
    payu_id = str(raw_payu_id).strip() if raw_payu_id is not None else ""
    refund_token = (
        str(raw_refund_token).strip() if raw_refund_token is not None else ""
    )
    raw_amount = request.data.get("amount", "")

    if not payu_id.isascii() or not payu_id.isdigit() or len(payu_id) > 255:
        return Response(
            {"error": "A valid PayU transaction ID is required"},
            status=status.HTTP_400_BAD_REQUEST,
        )
    if (
        not refund_token
        or len(refund_token) > 23
        or not refund_token.isascii()
        or not refund_token.isalnum()
    ):
        return Response(
            {"error": "refund_token must be alphanumeric and 1-23 characters long"},
            status=status.HTTP_400_BAD_REQUEST,
        )
    if not PAYU_REFUND_CALLBACK_URL:
        return Response(
            {"error": "PAYU_REFUND_CALLBACK_URL must be configured before refunds can be requested"},
            status=status.HTTP_503_SERVICE_UNAVAILABLE,
        )

    try:
        amount = Decimal(str(raw_amount))
        formatted_amount = amount.quantize(Decimal("0.01"))
        if not amount.is_finite() or amount <= 0 or amount != formatted_amount:
            raise InvalidOperation
    except (DecimalException, TypeError, ValueError):
        return Response(
            {"error": "amount must be positive with at most two decimal places"},
            status=status.HTTP_400_BAD_REQUEST,
        )

    command = "cancel_refund_transaction"
    data = {
        "key": settings.PAYU_KEY,
        "command": command,
        "var1": payu_id,
        "var2": refund_token,
        "var3": format(formatted_amount, ".2f"),
        "var5": PAYU_REFUND_CALLBACK_URL,
        "hash": _payu_postservice_hash(command, payu_id),
    }

    try:
        payu_response = _call_payu_postservice(data)
    except PayUApiError as exc:
        return Response(
            {"error": str(exc)},
            status=status.HTTP_502_BAD_GATEWAY,
        )

    if str(payu_response.get("status")) != "1":
        return Response(
            {
                "error": payu_response.get("msg", "PayU did not accept the refund request"),
                "payu_response": payu_response,
            },
            status=status.HTTP_502_BAD_GATEWAY,
        )

    return Response(
        {
            "message": payu_response.get("msg", "Refund request queued by PayU"),
            "refund_token": refund_token,
            "payu_response": payu_response,
        },
        status=status.HTTP_202_ACCEPTED,
    )


from .models import Room, RoomMember


_room_tables_ready = False


def check_room_tables_exist():
    """Create/upgrade the room tables once per process (ALTER TABLE takes a lock, so not per request)."""
    global _room_tables_ready
    if _room_tables_ready:
        return
    create_table_sql = """
    CREATE TABLE IF NOT EXISTS register_room (
        id BIGSERIAL PRIMARY KEY,
        name VARCHAR(255) NOT NULL,
        description TEXT,
        created_by INTEGER,
        status VARCHAR(20) NOT NULL DEFAULT 'active',
        created_at TIMESTAMP WITH TIME ZONE NOT NULL DEFAULT NOW()
    );

    ALTER TABLE register_room ADD COLUMN IF NOT EXISTS live_by INTEGER;
    ALTER TABLE register_room ADD COLUMN IF NOT EXISTS live_started_at TIMESTAMP WITH TIME ZONE;

    CREATE INDEX IF NOT EXISTS idx_register_room_status ON register_room (status);

    CREATE TABLE IF NOT EXISTS register_roommember (
        id BIGSERIAL PRIMARY KEY,
        room_id BIGINT NOT NULL REFERENCES register_room(id) ON DELETE CASCADE,
        user_id INTEGER NOT NULL,
        name VARCHAR(255) NOT NULL,
        phone VARCHAR(20) NOT NULL,
        role VARCHAR(20) NOT NULL DEFAULT 'speaker',
        is_online BOOLEAN NOT NULL DEFAULT FALSE,
        is_muted BOOLEAN NOT NULL DEFAULT TRUE,
        hand_raised BOOLEAN NOT NULL DEFAULT FALSE,
        joined_at TIMESTAMP WITH TIME ZONE NOT NULL DEFAULT NOW(),
        UNIQUE (room_id, user_id)
    );

    CREATE INDEX IF NOT EXISTS idx_register_roommember_room_id ON register_roommember (room_id);

    CREATE TABLE IF NOT EXISTS register_roommessage (
        id BIGSERIAL PRIMARY KEY,
        room_id BIGINT NOT NULL REFERENCES register_room(id) ON DELETE CASCADE,
        sender_id INTEGER NOT NULL,
        sender_name VARCHAR(255) NOT NULL,
        recipient_id INTEGER,
        text TEXT NOT NULL,
        created_at TIMESTAMP WITH TIME ZONE NOT NULL DEFAULT NOW()
    );

    CREATE INDEX IF NOT EXISTS idx_register_roommessage_room_id ON register_roommessage (room_id);
    """
    with connection.cursor() as cursor:
        cursor.execute(create_table_sql)
    _room_tables_ready = True


def _get_or_create_room_user(models, uid, name, phone, company_id=''):
    """Return (user_id, created) for the res.users whose login is the phone number."""
    existing_user = models.execute_kw(odoo_db, uid, odoo_password,
        'res.users', 'search', [[['login', '=', phone]]], {'limit': 1})
    if existing_user:
        return existing_user[0], False

    partner_id = models.execute_kw(odoo_db, uid, odoo_password,
        'res.partner', 'create', [{'name': name, 'phone': phone}])
    portal_group = models.execute_kw(odoo_db, uid, odoo_password,
        'ir.model.data', 'xmlid_to_res_id', ['base.group_portal'])
    user_vals = {
        'name': name,
        'login': phone,
        'partner_id': partner_id,
        'groups_id': [(6, 0, [portal_group])],
        'password': str(name) + '@123',
    }
    if company_id:
        user_vals['company_id'] = int(company_id)
        user_vals['company_ids'] = [(4, int(company_id))]
    user_id = models.execute_kw(odoo_db, uid, odoo_password,
        'res.users', 'create', [user_vals])
    models.execute_kw(odoo_db, uid, odoo_password,
        'res.partner', 'write', [[partner_id], {'user_id': user_id}])
    return user_id, True


def _odoo_connect():
    common = xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/common")
    uid = common.authenticate(odoo_db, odoo_username, odoo_password, {})
    if not uid:
        raise Exception("Odoo Authentication Failed")
    return xmlrpc.client.ServerProxy(f"{odoo_url}/xmlrpc/2/object"), uid


def _get_logged_in_room_user(request):
    """Logged-in user as (user_id, name, phone): Bearer token from jwt_token_user_list, else user_id in body."""
    user_id = None
    auth = request.META.get("HTTP_AUTHORIZATION", '')
    with connection.cursor() as cr:
        if auth.startswith("Bearer "):
            cr.execute("SELECT user_id FROM jwt_token_user_list WHERE jwt_token = %s",
                       (auth[len("Bearer "):].strip(),))
            row = cr.fetchone()
            user_id = row[0] if row else None
        if not user_id:
            user_id = request.data.get("user_id") or None
        if not user_id:
            return None
        # login is the phone for job seekers, but an email for admins/employers
        cr.execute("""SELECT U.id, P.name, COALESCE(NULLIF(P.phone, ''),
                CASE WHEN U.login NOT LIKE '%%@%%' THEN U.login END, '')
            FROM res_users U JOIN res_partner P ON P.id = U.partner_id
            WHERE U.id = %s""", (int(user_id),))
        row = cr.fetchone()
        if not row:
            return None
        return row[0], row[1], row[2][:20]  # RoomMember.phone max_length


def _add_room_members(room, members, company_id=''):
    """Add [{name, phone, role}] to the room, creating Odoo users when the phone is new."""
    if not members:
        return [], []
    models, uid = _odoo_connect()

    added, errors = [], []
    for member in members:
        name = (member.get("name") or '').strip()
        phone = (member.get("phone") or '').strip()
        role = member.get("role") or "speaker"
        if not name or not phone:
            errors.append({"member": member, "message": "name and phone are required"})
            continue
        user_id, user_created = _get_or_create_room_user(models, uid, name, phone, company_id)
        room_member, _ = RoomMember.objects.update_or_create(
            room=room, user_id=user_id,
            defaults={"name": name, "phone": phone, "role": role},
        )
        added.append({
            "member_id": room_member.id,
            "user_id": user_id,
            "name": name,
            "phone": phone,
            "role": role,
            "user_created": user_created,
        })
    return added, errors


@api_view(['POST'])
def create_room(request):
    """
    Create a group room (Clubhouse style). Login required: the logged-in user
    (Authorization Bearer token or user_id) becomes the host.
    Optional members [{name, phone, role}] are added too.
    """
    try:
        check_room_tables_exist()
        room_name = request.data.get("room_name")
        description = request.data.get("description", '')
        members = request.data.get("members") or []
        company_id = request.data.get("company_id", '')

        if not room_name:
            return JsonResponse({"success": False, "message": "room_name is required"}, status=400)
        if isinstance(members, str):
            members = json.loads(members)

        user_created = False
        logged_in = _get_logged_in_room_user(request)
        if not logged_in:
            return JsonResponse({"success": False,
                "message": "Please sign in to create a room"}, status=401)
        user_id, name, phone = logged_in

        room = Room.objects.create(name=room_name, description=description, created_by=user_id)
        RoomMember.objects.create(room=room, user_id=user_id, name=name or '',
                                  phone=phone or '', role='host')
        added, errors = _add_room_members(room, members, company_id)

        return JsonResponse({
            "success": True,
            "message": "Room created successfully",
            "data": {
                "room_id": room.id,
                "room_name": room.name,
                "description": room.description,
                "status": room.status,
                "host": {
                    "user_id": user_id,
                    "name": name,
                    "phone": phone,
                    "user_created": user_created,
                },
                "members": added,
                "errors": errors,
            }}, status=201)
    except Exception as e:
        return JsonResponse({"success": False, "message": str(e)}, status=500)


@api_view(['POST'])
def add_room_members(request):
    """Add members [{name, phone, role}] to an existing room."""
    try:
        check_room_tables_exist()
        room_id = request.data.get("room_id")
        members = request.data.get("members") or []
        company_id = request.data.get("company_id", '')
        if isinstance(members, str):
            members = json.loads(members)

        room = Room.objects.filter(id=room_id).first()
        if not room:
            return JsonResponse({"success": False, "message": "Room not found"}, status=404)
        if not members:
            return JsonResponse({"success": False, "message": "members is required"}, status=400)

        added, errors = _add_room_members(room, members, company_id)
        return JsonResponse({
            "success": True,
            "message": "Members added successfully",
            "data": {"room_id": room.id, "members": added, "errors": errors},
        }, status=200)
    except Exception as e:
        return JsonResponse({"success": False, "message": str(e)}, status=500)


@api_view(['GET'])
def list_rooms(request):
    """Open rooms anyone can join: only rooms with at least one person in them right now."""
    check_room_tables_exist()
    from django.db.models import Count, Q
    rooms = Room.objects.filter(status__in=['active', 'live']).annotate(
        online_count=Count('members', filter=Q(members__is_online=True)),
    ).filter(online_count__gt=0).order_by('-online_count', '-created_at')
    return JsonResponse({
        "success": True,
        "data": [{
            "room_id": room.id,
            "room_name": room.name,
            "description": room.description,
            "status": room.status,
            "online_count": room.online_count,
            "is_broadcasting": room.live_by is not None,
            "audio_ws": "ws/room/%s/<user_id>/" % room.id,
        } for room in rooms]}, status=200)


@api_view(['GET'])
def get_room(request):
    """Room details with its members."""
    check_room_tables_exist()
    room = Room.objects.filter(id=request.GET.get("room_id")).first()
    if not room:
        return JsonResponse({"success": False, "message": "Room not found"}, status=404)
    return JsonResponse({
        "success": True,
        "data": {
            "room_id": room.id,
            "room_name": room.name,
            "description": room.description,
            "status": room.status,
            "created_by": room.created_by,
            "members": list(room.members.values("id", "user_id", "name", "phone", "role",
                                                 "is_online", "is_muted", "hand_raised")),
            "audio_ws": "ws/room/%s/<user_id>/" % room.id,
        }}, status=200)





def get_address_component(components, component_type):

    for component in components:
        if component_type in component.get("types", []):
            return component.get("long_name", "")

    return ""


@api_view(['GET'])
def get_location_by_pincode(request):

    pincode = request.query_params.get(
        'pincode', ''
    ).strip()

    if not pincode:
        return Response({
            "success": False,
            "message": "Pincode is required."
        }, status=status.HTTP_400_BAD_REQUEST)

    # Basic validation: allow international postal-code formats
    if len(pincode) > 20 or not re.fullmatch(
        r'[A-Za-z0-9][A-Za-z0-9\s-]*',
        pincode
    ):
        return Response({
            "success": False,
            "message": "Invalid postal code format."
        }, status=status.HTTP_400_BAD_REQUEST)

    api_key = os.getenv("GOOGLE_API_KEY")

    if not api_key:
        return Response({
            "success": False,
            "message": "Google Maps API key is not configured."
        }, status=status.HTTP_500_INTERNAL_SERVER_ERROR)

    # Check cache
    cache_key = f"google_pincode_{pincode.lower()}"

    cached_data = cache.get(cache_key)

    if cached_data:
        return Response({
            "success": True,
            "source": "cache",
            "count": len(cached_data),
            "data": cached_data
        })

    url = "https://maps.googleapis.com/maps/api/geocode/json"

    params = {
        "components": f"postal_code:{pincode}",
        "key": api_key
    }

    try:

        response = requests.get(
            url,
            params=params,
            timeout=15
        )

        response.raise_for_status()

        result = response.json()

        google_status = result.get("status")

        if google_status == "ZERO_RESULTS":
            return Response({
                "success": False,
                "message": "Postal code not found."
            }, status=status.HTTP_404_NOT_FOUND)

        if google_status != "OK":
            return Response({
                "success": False,
                "message": "Google Geocoding API error.",
                "google_status": google_status,
                "details": result.get("error_message", "")
            }, status=status.HTTP_502_BAD_GATEWAY)

        locations = []

        for item in result.get("results", []):

            components = item.get(
                "address_components", []
            )

            geometry = item.get("geometry", {})
            coordinates = geometry.get("location", {})

            if "postal_code" not in item.get("types", []):
                continue

            locations.append({
                "pincode": get_address_component(
                    components, "postal_code"
                ),
                "latitude": coordinates.get("lat"),
                "longitude": coordinates.get("lng"),

                "city": (
                    get_address_component(
                        components, "locality"
                    )
                    or get_address_component(
                        components, "postal_town"
                    )
                    or get_address_component(
                        components, "administrative_area_level_2"
                    )
                ),

                "taluk": get_address_component(
                    components, "administrative_area_level_4"
                    ),

                "district": (get_address_component(
                    components, "administrative_area_level_2"
                    ) or get_address_component(
                        components, "administrative_area_level_3"
                    )
                ),

                "state": get_address_component(
                    components, "administrative_area_level_1"
                ),

                "country": get_address_component(
                    components, "country"
                ),

                "country_code": next(
                    (
                        component.get("short_name", "")
                        for component in components
                        if "country" in component.get("types", [])
                    ),
                    ""
                ),

                "formatted_address": item.get(
                    "formatted_address", ""
                ),

                "place_id": item.get("place_id"),

                "location_type": geometry.get(
                    "location_type", ""
                )
            })

        if not locations:
            return Response({
                "success": False,
                "message": "No matching postal code found."
            }, status=status.HTTP_404_NOT_FOUND)

        # Cache for 30 days
        cache.set(
            cache_key,
            locations,
            60 * 60 * 24 * 30
        )

        return Response({
            "success": True,
            "source": "Google Maps",
            "count": len(locations),
            "data": locations
        }, status=status.HTTP_200_OK)

    except requests.exceptions.Timeout:

        return Response({
            "success": False,
            "message": "Google Maps API request timed out."
        }, status=status.HTTP_504_GATEWAY_TIMEOUT)

    except requests.exceptions.RequestException:

        return Response({
            "success": False,
            "message": "Unable to connect to Google Maps."
        }, status=status.HTTP_502_BAD_GATEWAY)

    except (ValueError, TypeError):

        return Response({
            "success": False,
            "message": "Invalid response from Google Maps."
        }, status=status.HTTP_502_BAD_GATEWAY)


BLUE_COLLAR_VALUE = 'Blue Collar'   # TODO: match the value stored in hr_role
GREY_COLLAR_VALUE = 'Grey Collar'     # must match hr_role.collar_type exactly
WHITE_COLLAR_VALUE = 'White Collar'   # must match hr_role.collar_type exactly


@api_view(['GET'])
def get_blue_collar_profiles(request):
    return _get_collar_profiles(request, BLUE_COLLAR_VALUE)


@api_view(['GET'])
def get_grey_collar_profiles(request):
    return _get_collar_profiles(request, GREY_COLLAR_VALUE)


@api_view(['GET'])
def get_white_collar_profiles(request):
    return _get_collar_profiles(request, WHITE_COLLAR_VALUE)

def _get_collar_profiles(request, collar_value):
    role_id      = request.GET.get('role_id', '')
    company_id   = request.GET.get('company_id', '')
    applicant_id = request.GET.get('applicant_id', '')
    keywords     = request.GET.get('keywords', '').strip()
    page         = max(int(request.GET.get('page', 1)), 1)
    page_size    = min(int(request.GET.get('page_size', 20)), 100)
    offset       = (page - 1) * page_size

    # Applicant is blue collar if any applied job is for a blue collar role
    where = ["""EXISTS (
        SELECT 1 FROM applied_jobs aj
        JOIN hr_role hr ON hr.id = aj.job_role_id
        LEFT JOIN hr_job hj ON hj.id = aj.job_id
        WHERE aj.applicant_id = ha.id
          AND hr.collar_type = %s"""]          # TODO: real column name
    params = [collar_value]

    if role_id:
        where[0] += " AND hr.id = %s"
        params.append(role_id)
    if company_id:
        where[0] += " AND hj.company_id = %s"
        params.append(company_id)
    where[0] += ")"

    if applicant_id:
        where.append("ha.id = %s")
        params.append(applicant_id)
    if keywords:
        where.append("(ha.partner_name ILIKE %s OR ha.email_from ILIKE %s "
                     "OR ha.key_skills ILIKE %s)")
        params += [f'%{keywords}%'] * 3

    where_sql = " AND ".join(where)

    base = f"""
        FROM hr_applicant ha
        LEFT JOIN LATERAL (
            SELECT ia.id, ia.name, ia.mimetype
            FROM ir_attachment ia
            WHERE ia.res_model = 'hr.applicant' AND ia.res_id = ha.id
              AND ia.name NOT ILIKE '%%original%%'
              AND ia.name NOT ILIKE '%%Resume_video_%%'
              AND ia.name NOT ILIKE '%%Extracted_job_description_to_professional_Resume%%'
            ORDER BY ia.id DESC LIMIT 1
        ) att ON TRUE
        WHERE {where_sql}
    """

    with connection.cursor() as cursor:
        cursor.execute(f"SELECT COUNT(*) {base}", params)
        total = cursor.fetchone()[0]

        cursor.execute(f"""
            SELECT att.id   AS attachment_id,
                   att.name AS file_name,
                   att.mimetype,
                   ha.id    AS applicant_id,
                   ha.partner_name, ha.email_from, ha.partner_phone, ha.partner_mobile,
                   ha.date_of_birth, ha.qualification, ha.location,
                   ha.experience, ha.preferred_job_location, ha.key_skills,
                   ha.available_to_join_weeks,
                   (ha.applicant_image IS NOT NULL) AS has_image,
                   ha.age, ha.current_company, ha.current_designation,
                   ha.current_monthly_gross_salary, ha.relevant_experience, ha.gender
            {base}
            ORDER BY ha.id DESC
            
        """, params )
        cols = [c[0] for c in cursor.description]
        rows = [dict(zip(cols, row)) for row in cursor.fetchall()]

        ids = [r['applicant_id'] for r in rows]

        skills_map = {}
        if ids:
            cursor.execute("""
                SELECT rel.applicant_id, s.id, s.name
                FROM hr_applicant_skill_rel rel
                JOIN job_seeker_skill_master s ON s.id = rel.skill_id
                WHERE rel.applicant_id = ANY(%s)
            """, [ids])
            for app_id, sid, sname in cursor.fetchall():
                skills_map.setdefault(app_id, []).append(
                    {'skill_id': sid, 'skill_name': sname})
        # ---- Applied jobs for all applicants on this page (one query) ----
        job_sql = """
            SELECT aj.applicant_id,
                   aj.id            AS rec_id,
                   hj.id            AS job_post_id,
                   hj.name          AS job_post_name,
                   s.id             AS stage_id,
                   s.name           AS stage_name,
                   hr.id            AS role_id,
                   hr.name          AS role_name,
                   aj.salary_type          AS salary_type,
                   aj.expected_salary          AS expected_salary
            FROM applied_jobs aj
            LEFT JOIN hr_recruitment_stage s ON s.id = aj.stage_id
            LEFT JOIN hr_job hj              ON hj.id = aj.job_id
            LEFT JOIN hr_role hr             ON hr.id = aj.job_role_id
            WHERE aj.applicant_id = ANY(%s) and hr.collar_type = %s
        """
        job_params = [ids,collar_value]
        
        if role_id:
            job_sql += " AND hr.id = %s"
            job_params.append(role_id)
        if company_id:
            job_sql += " AND hj.company_id = %s"
            job_params.append(company_id)

        jobs_map = {}
        if ids:
            cursor.execute(job_sql, job_params)
            for j in cursor.fetchall():
                jobs_map.setdefault(j[0], []).append({
                    'rec_id': j[1],
                    'job_post_id': j[2],
                    'job_post_name': j[3],
                    'role_id': j[6],
                    'role_name': j[7],
                    'salary_type': j[8],
                    'expected_salary': j[9],
                })

        # ---- Languages for all applicants on this page (one query) ----
        lang_map = {}
        if ids:
            cursor.execute("""
                SELECT lang.applicant_id, lang.id, lang.language,lang.can_read,lang.can_speak,can_write
                FROM applicant_language lang
                WHERE lang.applicant_id = ANY(%s)
            """, [ids])
            for app_id, lid, lname,read,speak,write in cursor.fetchall():
                lang_map.setdefault(app_id, []).append(
                    {'language_id': lid, 'language_name': lname,'can_read':read,'can_speak':speak,'can_write':write})

    results = []
    for r in rows:
        aid = r['applicant_id']
        results.append({
            "attachment_id": r['attachment_id'],
            "file_name": r['file_name'],
            "mimetype": r['mimetype'],
            "url": f"{django_url}/view/resume?attachment_id={r['attachment_id']}"
                   if r['attachment_id'] else '',
            "applicant_id": aid,
            "applicant_name": r['partner_name'],
            "email": r['email_from'],
            "phone": r['partner_phone'],
            "mobile": r['partner_mobile'],
            "date_of_birth": str(r['date_of_birth']) if r['date_of_birth'] else None,
            "age": r['age'],
            "gender": r['gender'],
            "qualification": r['qualification'],
            "location": r['location'],
            "preferred_job_location": r['preferred_job_location'],
            "experience": r['experience'],
            "relevant_experience": r['relevant_experience'],
            "key_skills": r['key_skills'],
            "skills_data": skills_map.get(aid, []),
            "applied_job_details": jobs_map.get(aid, []),
            "language_details": lang_map.get(aid, []),
            "current_company": r['current_company'],
            "current_designation": r['current_designation'],
            "current_monthly_gross_salary": r['current_monthly_gross_salary'],
            "available_to_join_weeks": r['available_to_join_weeks'],
            "applicant_image_view_link":
                f"{django_url}/api/applicant-image/{aid}/" if r['has_image'] else None,
        })

    return JsonResponse({"count": total,  "results": results})
