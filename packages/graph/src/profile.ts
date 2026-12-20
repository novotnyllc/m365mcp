function label(value: unknown) {
  if (typeof value !== "string" || /[\p{Cc}\p{Cf}]/u.test(value)) return;
  const clean = value.normalize("NFC").trim();
  if (clean && clean.length <= 80 && /^[\p{L}\p{M}\p{N} .,&'’()_-]+$/u.test(clean)) return clean;
}

export function profileLabels(values: { name?: unknown; email?: unknown; nickname?: unknown }) {
  const name = label(values.name);
  const nickname = label(values.nickname);
  const email = values.email;
  const mailbox = typeof email === "string" && email.length <= 254 && /^[\p{L}\p{M}\p{N}._+'-]+@[\p{L}\p{N}.-]+$/u.test(email);
  return { ...(name && { name }), ...(nickname && { nickname }), ...(mailbox && { email }) };
}
