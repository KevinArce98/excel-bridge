import { llmsIndex, textResponse } from '../../lib/llms.mjs';

export function GET() {
  return textResponse(llmsIndex('es'));
}
