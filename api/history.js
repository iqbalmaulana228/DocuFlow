import { db } from 'hatchable';

export const access = 'user';
export const methods = ['GET', 'POST', 'DELETE'];

const MAX_INPUT_BYTES = 300 * 1024 * 1024;

function validInteger(value, max) {
  return Number.isSafeInteger(value) && value >= 0 && value <= max;
}

export default async function (req, res) {
  if (req.method === 'GET') {
    const limitValue = Number.parseInt(req.query?.limit ?? '20', 10);
    const limit = Number.isInteger(limitValue) ? Math.max(1, Math.min(limitValue, 50)) : 20;
    const rawCursor = req.query?.cursor;
    const cursor = rawCursor == null || rawCursor === '' ? null : String(rawCursor);

    if (cursor !== null && !/^\d+$/.test(cursor)) {
      return res.status(400).json({ error: 'Invalid history cursor.' });
    }

    const { rows } = await db.query(
      `SELECT id, tool_id, tool_name, input_count, input_bytes,
              output_count, output_bytes, status, duration_ms, created_at
         FROM document_jobs
        WHERE ($1::bigint IS NULL OR id < $1::bigint)
        ORDER BY id DESC
        LIMIT $2`,
      [cursor, limit + 1]
    );

    const hasMore = rows.length > limit;
    const items = rows.slice(0, limit);
    return res.json({
      items,
      nextCursor: hasMore ? String(items[items.length - 1].id) : null
    });
  }

  if (req.method === 'POST') {
    const body = req.body && typeof req.body === 'object' ? req.body : {};
    const toolId = typeof body.toolId === 'string' ? body.toolId.trim() : '';
    const toolName = typeof body.toolName === 'string' ? body.toolName.trim() : '';
    const inputCount = body.inputCount;
    const inputBytes = body.inputBytes;
    const outputCount = body.outputCount ?? 0;
    const outputBytes = body.outputBytes ?? 0;
    const durationMs = body.durationMs ?? 0;
    const status = body.status;

    if (!toolId || toolId.length > 80 || !toolName || toolName.length > 120) {
      return res.status(400).json({ error: 'Invalid tool metadata.' });
    }
    if (!Number.isInteger(inputCount) || inputCount < 1 || inputCount > 20 ||
        !validInteger(inputBytes, MAX_INPUT_BYTES) ||
        !Number.isInteger(outputCount) || outputCount < 0 || outputCount > 1000 ||
        !validInteger(outputBytes, Number.MAX_SAFE_INTEGER) ||
        !validInteger(durationMs, 86400000) ||
        !['success', 'failed', 'cancelled'].includes(status)) {
      return res.status(400).json({ error: 'Invalid processing metadata.' });
    }

    const { rows } = await db.query(
      `INSERT INTO document_jobs
         (tool_id, tool_name, input_count, input_bytes, output_count,
          output_bytes, status, duration_ms)
       VALUES ($1, $2, $3, $4, $5, $6, $7, $8)
       RETURNING id, tool_id, tool_name, input_count, input_bytes,
                 output_count, output_bytes, status, duration_ms, created_at`,
      [toolId, toolName, inputCount, inputBytes, outputCount,
       outputBytes, status, durationMs]
    );

    return res.status(201).json({ item: rows[0] });
  }

  if (req.method === 'DELETE') {
    const result = await db.query('DELETE FROM document_jobs');
    return res.json({ deleted: result.rowCount ?? result.changes ?? 0 });
  }

  return res.status(405).json({ error: 'Method not allowed.' });
}