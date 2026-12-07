# Database tables (Google Sheet "OKB Fund Utilization Database (backend)")

Each tab is one table. The first row holds the column names. `→` marks a column that points to another table.
Amounts are in **pesos** (₱, two decimals). Dates are `YYYY-MM-DD`. Timestamps are ISO 8601 with `+08:00`.

## Who sent what
| Table | One row per | Columns |
|---|---|---|
| **senders** | person who sends reports (matched by email) | sender_id, sender_name, sender_email, position, office, region_id →regions, first_seen_at, notes |
| **inbound_messages** | email (or chat message) that brought files | message_id, channel, received_at (email date and time), region_id →regions, subject, sender_id →senders, outlook_item_id, notes |
| **documents** | file saved in the Drive folder | document_id, region_id →regions, date_received, drive_name, drive_file_id, drive_url, original_source_url, storage_status, folder, notes, message_id →inbound_messages, duplicate_of →documents |

## Offices
| Table | One row per | Columns |
|---|---|---|
| **regions** | DPWH region (17) | region_id, short_name, pgd_region_label, regional_coverage, island_group, sort_order |
| **offices** | Regional Office or DEO (from the PGD "DPWH DEOs" list) | office_id, region_id →regions, office_name, short_name, office_type, pgd_no, on_pgd_list, remarks |
| **office_aliases** | other name used for an office in a report | alias_id, office_id →offices, alias_as_reported, first_seen_report_id →region_reports |

## Reports and figures
| Table | One row per | Columns |
|---|---|---|
| **region_reports** | version of a region's report | report_id, region_id →regions, report_as_of, primary_document_id →documents, report_kind, coverage_as_described, region_allotment_reported_php, recorded_at, recorded_by, monitor_version, reason |
| **report_documents** | file used by a report version | report_id →region_reports, document_id →documents, role (Primary / Supporting) |
| **fund_lines** | fund line of an office (an office can have more than one) | line_id, office_id →offices, line_label, opened_report_id, closed_report_id |
| **line_entries** | recorded figures of a line at one point in time (**append-only**) | entry_id, line_id →fund_lines, report_id →region_reports, document_id →documents, entry_type →entry_types, as_of_date, allotment_php, obligated_php, disbursed_php, stage_code →stages, saa_reference, status_remarks, supersedes_entry_id →line_entries, reason, recorded_at, recorded_by |
| **entry_details** | extra value on an entry (revised allotment, labels) | detail_id, entry_id →line_entries, attribute, value |
| **milestones** | procurement step date found in the remarks | milestone_id, entry_id →line_entries, step_code →procurement_steps, milestone_date, status, basis |
| **report_notes** | note written in a report | note_id, report_id →region_reports, seq, heading, note_text |
| **follow_ups** | follow-up the Secretariat raised | follow_up_id, region_id, report_id, update_label, kind, received_via, summary, requested_action, status, recorded_at |
| **follow_up_points** | point under a follow-up | point_id, follow_up_id →follow_ups, seq, point_type, point_text |

## Audit
| Table | One row per | Columns |
|---|---|---|
| **audit_log** | every write, in order (**append-only, hash-chained**) | audit_id, ts, actor, action, table_name, record_id, document_id, field, old_value, new_value, reason, prev_hash, row_hash |

`row_hash = SHA-256( prev_hash + "|" + audit_id|ts|actor|action|table_name|record_id|document_id|field|old_value|new_value|reason )`.
The first row's prev_hash is `GENESIS`. Changing or deleting any row breaks every hash after it.

## Lookup lists
**stages** (0–6), **procurement_steps** (plan → disbursement), **entry_types**:
BASELINE · NEW_LINE · UPDATE · CORRECTION · ADJUSTMENT · CLOSED

## Views (rebuilt by the script — never edit)
**v_current_lines** (latest entry of each open line) and **v_region_summary** (totals per region).
