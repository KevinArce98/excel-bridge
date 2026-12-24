import { llmsFull, textResponse } from '../../lib/llms.mjs';

export function GET() {
  return textResponse(llmsFull('es'));
}
