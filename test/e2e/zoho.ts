import { journey } from "./connector";

export const zohoJourney = (id: string, run: Parameters<typeof journey>[1], setup?: () => void) => journey(id, run, setup, "zoho");
