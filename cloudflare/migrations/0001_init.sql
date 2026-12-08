-- Users who can sign in. Only Admin / Approver / Account roles exist in this system.
CREATE TABLE users (
  emp_id     TEXT PRIMARY KEY,
  role       TEXT NOT NULL CHECK (role IN ('admin', 'approver', 'account')),
  pw_hash    TEXT NOT NULL,
  pw_salt    TEXT NOT NULL,
  pw_iter    INTEGER NOT NULL,
  updated_at INTEGER NOT NULL
);

CREATE TABLE sessions (
  token      TEXT PRIMARY KEY,
  emp_id     TEXT NOT NULL,
  role       TEXT NOT NULL,
  expires_at INTEGER NOT NULL
);
CREATE INDEX sessions_expires ON sessions (expires_at);

-- Failed sign-in counter, used to slow down password guessing.
CREATE TABLE login_attempts (
  emp_key      TEXT PRIMARY KEY,
  failures     INTEGER NOT NULL,
  window_start INTEGER NOT NULL
);

-- Replaces the ApproveStatus sheet as the source of truth.
-- key = JSON.stringify([normalizeDocNo(DocuNo), normalizeCompany(สาขา)]), same as overdueKey_ in Code.gs.
-- Text values are stored exactly as getApproveMap_ returned them (dates already formatted).
-- updated_at = 0 for rows imported from the sheet, so they are not mirrored back to it.
CREATE TABLE approvals (
  key           TEXT PRIMARY KEY,
  docu_no       TEXT NOT NULL,
  branch        TEXT NOT NULL,
  status        TEXT NOT NULL DEFAULT '',
  approved_by   TEXT NOT NULL DEFAULT '',
  approved_date TEXT NOT NULL DEFAULT '',
  deliv_date    TEXT NOT NULL DEFAULT '',
  remark        TEXT NOT NULL DEFAULT '',
  recp_no       TEXT NOT NULL DEFAULT '',
  recp_date     TEXT NOT NULL DEFAULT '',
  meta          TEXT,
  updated_at    INTEGER NOT NULL
);
CREATE INDEX approvals_updated ON approvals (updated_at);
