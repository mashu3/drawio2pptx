/** Look up a name from a diagram in a table. Names such as "constructor" are not mistaken for entries. */
export function lookup<T>(table: Record<string, T>, key: string): T | undefined {
  return Object.hasOwn(table, key) ? table[key] : undefined;
}
