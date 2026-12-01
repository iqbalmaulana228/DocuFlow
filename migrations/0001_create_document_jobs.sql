CREATE TABLE document_jobs (
  id BIGSERIAL PRIMARY KEY,
  user_id TEXT NOT NULL,
  tool_id TEXT NOT NULL CHECK (length(tool_id) <= 80),
  tool_name TEXT NOT NULL CHECK (length(tool_name) <= 120),
  input_count INTEGER NOT NULL CHECK (input_count BETWEEN 1 AND 20),
  input_bytes BIGINT NOT NULL CHECK (input_bytes >= 0),
  output_count INTEGER NOT NULL DEFAULT 0 CHECK (output_count >= 0),
  output_bytes BIGINT NOT NULL DEFAULT 0 CHECK (output_bytes >= 0),
  status TEXT NOT NULL CHECK (status IN ('success', 'failed', 'cancelled')),
  duration_ms INTEGER NOT NULL DEFAULT 0 CHECK (duration_ms >= 0),
  created_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE INDEX document_jobs_user_id_id_idx
  ON document_jobs (user_id, id DESC);