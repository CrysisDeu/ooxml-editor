/**
 * Excel's rules for a sheet name: the XLSX editor refuses a name that breaks them, and the
 * round-trip harness (L12, review 10 finding 2) fails a save whose workbook has a new one.
 */
const same = (a: string, b: string) => a.toUpperCase() === b.toUpperCase();

/** A message, or null when the name is fine. */
export function badSheetName(name: string, existing: readonly string[], except?: string): string | null {
  if (!name.trim()) return "A sheet name cannot be empty.";
  if (name.length > 31) return "A sheet name can have at most 31 characters.";
  if (/[\\/?*[\]:]/.test(name)) return "A sheet name cannot contain \\ / ? * [ ] or :";
  if (name.startsWith("'") || name.endsWith("'")) return "A sheet name cannot start or end with an apostrophe.";
  if (same(name, "History")) return '"History" is reserved by Excel.';
  if (existing.some((n) => same(n, name) && !(except && same(n, except)))) return `There is already a sheet named "${name}".`;
  return null;
}
