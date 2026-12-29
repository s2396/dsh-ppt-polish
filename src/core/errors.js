export class WorkbenchError extends Error {
  /**
   * @param {string} code
   * @param {string} message
   * @param {Record<string, unknown>} [details]
   */
  constructor(code, message, details) {
    super(message)
    this.name = 'WorkbenchError'
    this.code = code
    this.details = details
  }
}

/**
 * @param {unknown} error
 * @returns {{ code: string, message: string, details?: unknown }}
 */
export function errorPayload(error) {
  if (error instanceof WorkbenchError) {
    return { code: error.code, message: error.message, ...(error.details === undefined ? {} : { details: error.details }) }
  }
  return { code: 'INTERNAL_ERROR', message: error instanceof Error ? error.message : String(error) }
}
