import { journey } from "./connector";

export const microsoftJourney = (id: string, run: Parameters<typeof journey>[1], setup?: () => void) => journey(id, run, setup, "microsoft");
