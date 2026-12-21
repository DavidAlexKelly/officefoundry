/**
 * The Excel op reference for the AI bridge, written from the DSL's own zod
 * schema (workbook-dsl.ts) so it cannot drift from what the executor accepts:
 * one line per op, its fields and their shapes.
 */
import { z } from 'zod'
import { workbookOperationSchema } from '@genoffice/xlsx-gateway/domain/workbook-dsl'

type Json = Record<string, unknown>

const DEPTH = 3

function shape(schema: Json | undefined, depth: number, defs: Json): string {
  if (!schema) return 'any'
  if (typeof schema.$ref === 'string') {
    const key = schema.$ref.split('/').pop() ?? ''
    return depth > 0 ? shape(defs[key] as Json | undefined, depth, defs) : key
  }
  if ('const' in schema) return JSON.stringify(schema.const)
  if (Array.isArray(schema.enum)) return schema.enum.map((v) => JSON.stringify(v)).join('|')
  const union = (schema.anyOf ?? schema.oneOf) as Json[] | undefined
  if (Array.isArray(union)) {
    const parts = [...new Set(union.map((s) => shape(s, depth, defs)))]
    return parts.join('|')
  }
  const type = schema.type
  if (Array.isArray(type)) return type.join('|')
  if (type === 'array') return `${wrap(shape(schema.items as Json | undefined, depth, defs))}[]`
  if (type === 'object') {
    const props = schema.properties as Record<string, Json> | undefined
    if (!props) return 'object'
    if (depth <= 0) return '{…}'
    const required = new Set((schema.required as string[] | undefined) ?? [])
    const fields = Object.entries(props).map(
      ([name, s]) => `${name}${required.has(name) ? '' : '?'}:${shape(s, depth - 1, defs)}`,
    )
    return `{${fields.join(', ')}}`
  }
  if (type === 'integer') return 'int'
  return typeof type === 'string' ? type : 'any'
}

const wrap = (text: string) => (text.includes('|') ? `(${text})` : text)

/** `op_name {field:type, optional?:type, …}`, one line per op */
export function excelOpSignatures(): string {
  return workbookOperationSchema.options
    .map((option) => {
      const json = z.toJSONSchema(option, { unrepresentable: 'any', io: 'input' }) as Json
      const defs = ((json.$defs ?? json.definitions) as Json | undefined) ?? {}
      const props = { ...(json.properties as Record<string, Json>) }
      const name = (props.op as Json | undefined)?.const
      delete props.op
      const body = shape({ ...json, properties: props }, DEPTH, defs)
      return `${String(name)} ${body}`
    })
    .join('\n')
}
