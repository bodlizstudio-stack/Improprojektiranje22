import path from "node:path";

/**
 * Lokalna podatkovna mapa. Privzeto `./data`, za teste pa `LOCAL_DATA_DIR`,
 * da avtomatski zagon nikoli ne piše v uporabnikovo evidenco.
 */
export function getLocalDataDir(): string {
  const configured = process.env.LOCAL_DATA_DIR?.trim();
  if (configured) {
    return path.resolve(configured);
  }
  return path.resolve(process.cwd(), "data");
}
