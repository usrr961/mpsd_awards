"""Import roster and Google Form exports into the local database."""

import csv
import re
from datetime import date
from pathlib import Path
from typing import Any, Iterable, Optional

import jwt

from config import JWT_SECRET_KEY, MICROSOFT_COUNSELOR_BLURB_PROMPT
from database import PinHistory, SessionLocal, Student, Submission


def active_graduation_years(as_of: Optional[date] = None) -> list[int]:
    """Return the four active graduating classes using a July 1 rollover."""
    today = as_of or date.today()
    senior_year = today.year + 1 if today.month >= 7 else today.year
    return [senior_year + offset for offset in range(4)]


def current_academic_year(as_of: Optional[date] = None) -> str:
    """Return the current academic year using a July 1 rollover."""
    today = as_of or date.today()
    start_year = today.year if today.month >= 7 else today.year - 1
    return f"{start_year}-{start_year + 1}"


def _rows_from_file(path: Any) -> Iterable[dict[str, Any]]:
    path = Path(path)
    if path.suffix.lower() == ".csv":
        with path.open(newline="", encoding="utf-8-sig") as file:
            yield from csv.DictReader(file)
        return
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        from openpyxl import load_workbook

        workbook = load_workbook(path, read_only=True, data_only=True)
        sheet = workbook.active
        rows = sheet.iter_rows(values_only=True)
        headers = [str(value or "").strip() for value in next(rows)]
        for values in rows:
            yield dict(zip(headers, values))
        return
    raise ValueError("Supported files are CSV, XLSX, and XLSM")


def _value(row: dict[str, Any], *names: str) -> str:
    normalized = {re.sub(r"[^a-z0-9]", "", str(key).lower()): value for key, value in row.items()}
    for name in names:
        value = normalized.get(re.sub(r"[^a-z0-9]", "", name.lower()))
        if value is not None and str(value).strip():
            return str(value).strip()
    return ""


def is_student_award_history_file(path: Any) -> bool:
    """Identify the student-per-row annual pin history export format."""
    rows = iter(_rows_from_file(path))
    try:
        headers = {
            re.sub(r"[^a-z0-9]", "", str(key).lower())
            for key in next(rows).keys()
        }
    except StopIteration:
        return False
    required = {"studentid", "classof"} | {f"grade{grade:02d}pin" for grade in range(9, 13)}
    return required.issubset(headers)


def import_student_directory(path: Any, session=None, *, graduate_missing=False) -> int:
    """Upsert roster records and optionally graduate active students missing from the roster."""
    owns_session = session is None
    session = session or SessionLocal()
    seen_emails: set[str] = set()
    try:
        for row in _rows_from_file(path):
            email = _value(row, "email", "email address").lower()
            if not email:
                continue
            graduation_year = _value(row, "graduation year", "class year", "expected graduation")
            is_active = True
            if graduation_year:
                try:
                    is_active = int(float(graduation_year)) in active_graduation_years()
                except ValueError:
                    pass
            seen_emails.add(email)
            student = session.query(Student).filter_by(email=email).one_or_none()
            if student is None:
                student = Student(email=email)
                session.add(student)
            student.student_id = _value(row, "student id", "student number", "id") or student.student_id
            student.full_name = _value(row, "full name", "name", "student name") or student.full_name
            student.grade_level = _value(row, "grade", "grade level") or student.grade_level
            student.counselor_email = _value(row, "counselor email", "counselor") or student.counselor_email
            student.parent_email = _value(row, "parent email", "parent email address", "guardian email") or student.parent_email
            rubric_score = _value(row, "owl rubric score", "owl score", "rubric score")
            if rubric_score:
                try:
                    student.owl_rubric_score = int(float(rubric_score))
                except ValueError:
                    pass
            student.status = "ACTIVE" if is_active else "GRADUATED"
        if graduate_missing:
            for student in session.query(Student).filter_by(status="ACTIVE"):
                if student.email not in seen_emails:
                    student.status = "GRADUATED"
        if owns_session:
            session.commit()
        return len(seen_emails)
    except Exception:
        if owns_session:
            session.rollback()
        raise
    finally:
        if owns_session:
            session.close()


def rollover_students(path: Any, session=None) -> dict[str, int]:
    """Advance active students one grade and append students from the new roster.

    The roster is used for new students and updated directory details. Existing
    active students are advanced from their stored grade; grade 12 students
    become graduated after rollover.
    """
    owns_session = session is None
    session = session or SessionLocal()
    added = 0
    updated = 0
    graduated = 0
    try:
        rows = list(_rows_from_file(path))
        roster = {}
        for row in rows:
            email = _value(row, "email", "email address").lower()
            if email:
                roster[email] = row

        for student in session.query(Student).filter_by(status="ACTIVE").all():
            try:
                current_grade = int(str(student.grade_level).strip())
            except (TypeError, ValueError):
                current_grade = None
            if current_grade is None:
                continue
            if current_grade >= 12:
                student.status = "GRADUATED"
                graduated += 1
            else:
                student.grade_level = str(current_grade + 1)
                updated += 1
            row = roster.get(student.email)
            if row:
                student.full_name = _value(row, "full name", "name", "student name") or student.full_name
                student.counselor_email = _value(row, "counselor email", "counselor") or student.counselor_email
                student.parent_email = _value(row, "parent email", "parent email address", "guardian email") or student.parent_email

        existing_emails = {student.email for student in session.query(Student)}
        for email, row in roster.items():
            if email in existing_emails:
                continue
            student = Student(email=email, student_id=_value(row, "student id", "student number", "id"),
                              full_name=_value(row, "full name", "name", "student name"),
                              grade_level=_value(row, "grade", "grade level"),
                              counselor_email=_value(row, "counselor email", "counselor"), status="ACTIVE")
            student.parent_email = _value(row, "parent email", "parent email address", "guardian email")
            rubric_score = _value(row, "owl rubric score", "owl score", "rubric score")
            if rubric_score:
                try:
                    student.owl_rubric_score = int(float(rubric_score))
                except ValueError:
                    pass
            session.add(student)
            added += 1
        if owns_session:
            session.commit()
        return {"added": added, "updated": updated, "graduated": graduated}
    except Exception:
        if owns_session:
            session.rollback()
        raise
    finally:
        if owns_session:
            session.close()


def import_form_responses(path: Any, session=None, *, skip_existing_upload_urls=False) -> int:
    """Import service-hour rows from a local CSV or Excel file."""
    return import_form_response_rows(
        _rows_from_file(path),
        session=session,
        skip_existing_upload_urls=skip_existing_upload_urls,
    )


def import_form_response_rows(rows: Iterable[dict[str, Any]], session=None, *, skip_existing_upload_urls=False) -> int:
    """Import hours matched by email, student ID, or an unambiguous student name."""
    owns_session = session is None
    session = session or SessionLocal()
    imported = 0
    school_year = current_academic_year()
    try:
        students = session.query(Student).all()
        by_email = {}
        by_student_id = {}
        by_name = {}
        for student in students:
            by_email.setdefault(student.email.strip().casefold(), []).append(student)
            if student.student_id:
                by_student_id.setdefault(student.student_id.strip().casefold(), []).append(student)
            normalized_name = " ".join((student.full_name or "").split()).casefold()
            if normalized_name:
                by_name.setdefault(normalized_name, []).append(student)

        existing_upload_urls = set()
        if skip_existing_upload_urls:
            existing_upload_urls = {
                url for (url,) in session.query(Submission.file_upload_url).filter(
                    Submission.file_upload_url.isnot(None),
                    Submission.file_upload_url != "",
                )
            }

        for row in rows:
            email = _value(row, "email", "email address").lower()
            student_id = _value(row, "student id", "student number")
            student_name = " ".join(_value(row, "student name", "full name", "name").split())
            hours_text = _value(row, "hours", "hours submitted", "service hours")
            file_upload_url = _value(row, "file upload url", "file upload")
            if not (email or student_id or student_name) or not hours_text:
                continue
            if skip_existing_upload_urls and file_upload_url and file_upload_url in existing_upload_urls:
                continue
            try:
                hours = float(hours_text)
            except ValueError:
                continue

            identifier_matches = []
            if email:
                matches = by_email.get(email.casefold(), [])
                if matches:
                    identifier_matches.append({student.id: student for student in matches})
            if student_id:
                matches = by_student_id.get(student_id.casefold(), [])
                if matches:
                    identifier_matches.append({student.id: student for student in matches})
            if student_name:
                matches = by_name.get(student_name.casefold(), [])
                if matches:
                    identifier_matches.append({student.id: student for student in matches})

            if identifier_matches:
                matching_ids = set.intersection(*(set(matches) for matches in identifier_matches))
                student = identifier_matches[0][next(iter(matching_ids))] if len(matching_ids) == 1 else None
                has_conflicting_matches = not matching_ids
            else:
                student = None
                has_conflicting_matches = False

            if has_conflicting_matches:
                continue
            if identifier_matches and student is None:
                continue
            if student is None:
                if not email:
                    continue
                student = Student(email=email, status="ACTIVE")
                session.add(student)
                session.flush()
                by_email.setdefault(email.casefold(), []).append(student)
            session.add(Submission(student_id=student.id, school_year=school_year, hours_submitted=hours,
                                   file_upload_url=file_upload_url))
            if file_upload_url:
                existing_upload_urls.add(file_upload_url)
            imported += 1
        if owns_session:
            session.commit()
        return imported
    except Exception:
        if owns_session:
            session.rollback()
        raise
    finally:
        if owns_session:
            session.close()


def import_student_award_history(path: Any, session=None) -> int:
    """Import grade-specific pin awards from a student-per-row history export."""
    if not is_student_award_history_file(path):
        raise ValueError("File does not contain the expected student award-history columns")
    owns_session = session is None
    session = session or SessionLocal()
    imported = 0
    try:
        students = session.query(Student).all()
        by_id = {student.student_id: student for student in students if student.student_id}
        by_normalized_id = {}
        for student in students:
            if student.student_id:
                by_normalized_id.setdefault(student.student_id.lstrip("0"), []).append(student)

        for row in _rows_from_file(path):
            student_id = _value(row, "student id")
            student = by_id.get(student_id)
            if student is None:
                candidates = by_normalized_id.get(student_id.lstrip("0"), [])
                if len(candidates) == 1:
                    student = candidates[0]
            if student is None:
                continue
            try:
                class_year = int(float(_value(row, "class of")))
            except ValueError:
                continue
            for grade in range(9, 13):
                award = _value(row, f"grade {grade:02d} pin")
                if not award or award.casefold() == "hour<req":
                    continue
                start_year = class_year - (13 - grade)
                academic_year = f"{start_year}-{start_year + 1}"
                existing_award = (session.query(PinHistory)
                                  .filter_by(student_id=student.id, academic_year=academic_year,
                                             pin_awarded=award)
                                  .first())
                if existing_award:
                    continue
                conflicting_award = (session.query(PinHistory)
                                     .filter_by(student_id=student.id, academic_year=academic_year)
                                     .filter(PinHistory.pin_awarded != "Owl")
                                     .first())
                if conflicting_award and award != "Owl":
                    raise ValueError(
                        f"Conflicting pin history for {student.student_id} in {academic_year}: "
                        f"{conflicting_award.pin_awarded} vs {award}"
                    )
                session.add(PinHistory(student_id=student.id, academic_year=academic_year,
                                       pin_awarded=award))
                imported += 1
        if owns_session:
            session.commit()
        return imported
    except Exception:
        if owns_session:
            session.rollback()
        raise
    finally:
        if owns_session:
            session.close()


def import_counselor_form_responses(path: Any, session=None, *, require_token=True) -> int:
    """Import Google Form counselor responses with a valid student JWT."""
    return import_counselor_form_response_rows(
        _rows_from_file(path), session=session, require_token=require_token
    )


def import_counselor_form_response_rows(rows: Iterable[dict[str, Any]], session=None, *, require_token=True) -> int:
    """Import counselor response rows from a Google or Microsoft Forms export."""
    owns_session = session is None
    session = session or SessionLocal()
    imported = 0
    try:
        for row in rows:
            student_id = _value(row, "student id")
            student_name = _value(row, "student name")
            writeup = _value(row, "owl pin blurb")
            token = _value(row, "jwt (do not edit)", "jwt")
            confirmation = _value(row, "confirm").strip().casefold()
            if not student_id or not writeup or not confirmation.startswith("yes") or "nominate" not in confirmation:
                continue
            if require_token and not token:
                continue
            if require_token and writeup.casefold() == MICROSOFT_COUNSELOR_BLURB_PROMPT.casefold():
                continue
            student = session.query(Student).filter_by(student_id=student_id).one_or_none()
            if student is None and student_name:
                student = session.query(Student).filter_by(full_name=student_name).one_or_none()
            if student is None:
                continue
            if token:
                try:
                    payload = jwt.decode(token, JWT_SECRET_KEY, algorithms=["HS256"])
                    if int(payload.get("student_id")) != student.id:
                        continue
                except (jwt.PyJWTError, TypeError, ValueError):
                    continue
            record = (session.query(PinHistory).filter_by(student_id=student.id, pin_awarded="Owl")
                      .order_by(PinHistory.id.desc()).first())
            if record is None:
                record = PinHistory(student_id=student.id, academic_year="", pin_awarded="Owl")
                session.add(record)
            record.owl_writeup = writeup
            record.owl_requested = True
            imported += 1
        if owns_session:
            session.commit()
        return imported
    except Exception:
        if owns_session:
            session.rollback()
        raise
    finally:
        if owns_session:
            session.close()
