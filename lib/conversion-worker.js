import { parseDocument, serializeDocument } from './convert.js';

process.once('message', async ({ operation, name, buffer, doc, format, kind }) => {
  try {
    const result = operation === 'parse'
      ? await parseDocument(name, Buffer.from(buffer))
      : await serializeDocument(doc, format, kind);
    process.send({ result });
  } catch (err) {
    process.send({ error: { message: err.message, status: err.status || 400 } });
  }
});
