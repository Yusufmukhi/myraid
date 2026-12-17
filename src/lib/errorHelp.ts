export interface ExplainedError {
  message: string
  fix: string | null
}

const ERROR_FIX_RULES: Array<{ pattern: RegExp; fix: string }> = [
  {
    pattern: /invalid login|invalid credentials|incorrect.*password|wrong password|invalid username/i,
    fix: 'Check your username or registered email and re-type your password (passwords are case-sensitive).',
  },
  {
    pattern: /temporarily locked|account locked/i,
    fix: 'Wait for the lockout cooldown to finish or ask an Owner/Admin to reset your password in Team Members.',
  },
  {
    pattern: /attempt\(s\) remaining/i,
    fix: 'Double-check Caps Lock and your spelling before retrying so your account does not lock.',
  },
  {
    pattern: /must contain a mix|at least 10 characters|too weak|permanent password/i,
    fix: 'Use at least 10 characters including an uppercase letter, a lowercase letter, and a number.',
  },
  {
    pattern: /passwords do not match|confirm password/i,
    fix: 'Re-type both password fields identically before saving.',
  },
  {
    pattern: /client already exists/i,
    fix: 'Search for this client in Client Directory and edit the existing card instead of creating a duplicate.',
  },
  {
    pattern: /bill no is required/i,
    fix: 'Enter the Invoice / Bill No in the Dispatch form, or turn on Special Discount in the quotation if dispatching without a bill.',
  },
  {
    pattern: /formula must start with =/i,
    fix: 'Start your cell formula with "=" (for example: =C5+10).',
  },
  {
    pattern: /unsaved|save (?:your )?(?:changes|calculation details changes)? ?first/i,
    fix: 'Click the Save button in the top bar first, then retry exporting or switching tabs.',
  },
  {
    pattern: /locked.*staff|staff.*locked|owner\s*\/\s*admin|permission denied|only owners|cannot alter calculation/i,
    fix: 'This action requires Owner or Admin approval. Ask an Owner/Admin to update or unlock it.',
  },
  {
    pattern: /discount.*10%|exceed.*discount|staff.*discount/i,
    fix: 'Keep discount at 10% or lower, or click "Request Admin Approval" next to the discount field.',
  },
  {
    pattern: /cannot be empty|enter a .*name|please enter|required/i,
    fix: 'Fill in all required fields marked with * before clicking Save.',
  },
  {
    pattern: /projects_status_check|violates check constraint/i,
    fix: 'Run the latest Supabase schema/patch SQL so the database allows this status.',
  },
  {
    pattern: /failed to fetch|network|timed out|timeout|server calculation failed|cannot reach/i,
    fix: 'Check your internet connection and click Retry or Save again. Your local changes are still safe on screen.',
  },
  {
    pattern: /expired|invalid token|jwt/i,
    fix: 'Sign out and sign back in to refresh your workspace session.',
  },
]

/**
 * Pairs a raw error string with a concise, actionable fix instruction when
 * one is not already present in the message.
 */
export function explainErrorWithFix(rawMessage: string): ExplainedError {
  const clean = String(rawMessage || 'Something went wrong.').trim()
  if (/fix:/i.test(clean)) {
    return { message: clean, fix: null }
  }
  for (const rule of ERROR_FIX_RULES) {
    if (rule.pattern.test(clean)) {
      return { message: clean, fix: rule.fix }
    }
  }
  return {
    message: clean,
    fix: 'Review the highlighted inputs above and try again.',
  }
}

/**
 * Formats an error and its recommended fix as a single readable string.
 */
export function formatErrorWithFixText(rawMessage: string): string {
  const { message, fix } = explainErrorWithFix(rawMessage)
  return fix ? `${message} — Fix: ${fix}` : message
}
