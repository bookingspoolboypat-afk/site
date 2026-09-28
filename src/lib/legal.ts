import { site } from "./site";
export const legal = {
  entity: process.env.NEXT_PUBLIC_LEGAL_NAME ?? site.name,
  state: process.env.NEXT_PUBLIC_LEGAL_STATE ?? "the State of Florida",
  updated: "September 28, 2026",
};
