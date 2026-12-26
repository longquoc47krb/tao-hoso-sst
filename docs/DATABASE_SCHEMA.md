# Cơ sở dữ liệu (SQLite)

File Excel là nguồn đối chiếu chính cho số đã cấp. SQLite giữ nghiệp vụ, lịch sử, cấu hình, chỉ mục. DB đặt trên ổ máy, không đặt trong thư mục Drive.

## ERD

```mermaid
erDiagram
  companies ||--o{ students : "co"
  companies ||--o{ training_orders : "dat"
  training_types ||--o{ training_groups : ""
  training_groups ||--o{ training_classes : ""
  training_orders ||--o{ training_classes : ""
  training_classes ||--o{ training_enrollments : ""
  students ||--o{ training_enrollments : ""
  training_orders ||--o{ training_sessions : ""
  training_sessions ||--o{ session_modules : ""
  training_subjects ||--o{ session_modules : ""
  instructors ||--o{ instructor_assignments : ""
  session_modules ||--o{ instructor_assignments : ""
  training_sessions ||--o{ session_classes : ""
  training_classes ||--o{ session_classes : ""
  training_sessions ||--o{ session_attendance : ""
  students ||--o{ session_attendance : ""
  session_attendance ||--o{ attendance_enrollment_links : ""
  training_enrollments ||--o{ attendance_enrollment_links : ""
  training_enrollments ||--o| certificates : ""
  training_enrollments ||--o| safety_cards : ""
```

## Quy ước

Khóa chính `id INTEGER`; không dùng họ tên làm khóa. Ngày dạng ISO `YYYY-MM-DD`, giờ `HH:MM`. Bảng nghiệp vụ có `created_at`, `updated_at`. `PRAGMA foreign_keys=ON`.

## Bảng

| Bảng | Cột chính |
|---|---|
| companies | name, name_key, tax_code, address |
| students | company_id, full_name, name_key, birth_date, birth_year, gender, id_number (TEXT), employee_code, job_title, department |
| instructors | code, full_name, degree, major, active |
| instructor_qualifications | instructor_id, kind, number, issued_on, expires_on, file_path, confirmed_by |
| instructor_subjects | instructor_id, subject_id, confirmed_on |
| training_types | code (ND44, ND25, ND62, SCC), version, effective_from, effective_to |
| training_groups | type_id, code, hours_first, hours_periodic, output (cert/card/book), valid_years |
| training_subjects | type_id, group_id, name, category, required_hours, sharing_policy, equipment, max_class_size |
| subject_compatibility | subject_a, subject_b, condition |
| shared_subject_rules | type_id, subject_id, sharing_policy, duration_rule, effective_from, effective_to, is_active |
| shared_subject_groups | rule_id, group_id |
| training_orders | gct_number, company_id, type_id, start_date, end_date, place, mode, owner, status |
| training_classes | order_id, group_id, subject_title, is_periodic, sign_date |
| training_enrollments | class_id, student_id, result, note; UNIQUE(class_id, student_id) |
| training_sessions | order_id, date, start, end, break_minutes, status, source |
| session_classes | session_id, class_id |
| session_groups | session_id, group_id (suy ra từ session_classes, lưu để lọc) |
| session_modules | session_id, subject_id, start, end |
| module_classes | module_id, class_id (module nào áp dụng cho lớp nào) |
| instructor_assignments | module_id, instructor_id |
| training_schedules | order_id, mode, is_current, explanation_json, confirmed_by, confirmed_at |
| session_attendance | session_id, student_id, status, actual_minutes; **UNIQUE(session_id, student_id)** |
| attendance_enrollment_links | attendance_id, enrollment_id, credited_minutes; UNIQUE cặp |
| certificates | enrollment_id, sequence_id, number, number_text, year, status, file_id, row |
| safety_cards | như certificates |
| numbering_sequences | scope_key, pattern, year, last_seen; UNIQUE(scope_key, year) |
| document_templates | name, type_id, group_id, version, path, output_dir, name_rule |
| template_mappings | template_id, sheet, kind (column/cell), field, ref |
| file_registry | path, kind, year, company_id, sha256, mtime |
| import_batches | order_id, source_name, sha256, raw_json, column_map_json |
| export_batches | order_id, state, preview_hashes_json, journal_json, error |
| audit_logs | at, actor, action, entity, entity_id, before_json, after_json |
| backups | export_id, original_path, backup_path, sha256 |
| settings | key, value |

So với yêu cầu gốc, thêm `training_classes`, `session_classes`, `session_modules`, `module_classes`, `subject_compatibility`: một nhóm 3 có nhiều lớp và một buổi ghép có nhiều module.

CCCD lưu đầy đủ, không che (đã chốt). Log kỹ thuật không chứa CCCD. DB đặt ngoài thư mục đồng bộ.

## Chỉ mục

`students(company_id, name_key)`, `certificates(sequence_id, year, number)`, `training_sessions(date)`, `file_registry(path)`.
