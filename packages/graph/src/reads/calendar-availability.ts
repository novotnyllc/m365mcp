import { availabilitySpecs } from "../calendar-availability.ts";
import { defineRead, type ReadContract } from "../contracts.ts";

export const availabilityReads: readonly ReadContract[] = Object.freeze(availabilitySpecs().map(spec => {
  const self = spec.target === "users";
  const suggestion = "meetingTimes" in spec;
  const label = {
    en: (suggestion ? "Find 30-minute meeting times" : "Check free and busy times") + (self ? " (signed-in user ID)" : ""),
    es: (suggestion ? "Buscar horarios para una reunión de 30 minutos" : "Consultar disponibilidad") + (self ? " (id. del usuario actual)" : ""),
    ja: (suggestion ? "30分の会議の候補日時を検索" : "空き時間を確認") + (self ? "（サインイン中のユーザー ID）" : ""),
  };
  return defineRead({
    ...spec, label, terms: Object.values(label).join(" "),
    description: "Exchange sharing rules apply to supplied addresses, including external addresses. " +
      (suggestion ? "Suggest up to five half-hour work slots when you and all requested attendees are free. Check one to five addresses over up to 31 days. No invitation is sent."
        : "Check half-hour availability for up to five addresses over up to 31 days as the signed-in user. No event details are returned."),
    example: { [suggestion ? "attendees" : "schedules"]: ["member@example.org"],
      startDateTime: "2030-01-07T09:00:00Z", endDateTime: "2030-01-07T17:00:00Z" },
  });
}));
