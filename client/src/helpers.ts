/** Small helpers shared by several screens and by the SharePoint file code. */

/** The text of an error to show the user, or the given fallback when it is not an Error. */
export const message = (error: unknown, fallback: string) => (error instanceof Error ? error.message : fallback);

/** A lookup from id to item. */
export const byId = <T extends { id: string }>(items: T[]) => new Map(items.map((item) => [item.id, item]));
