/** Whether a painted shape comes from the slide's layout or master, so the slide itself has no such shape. */
export function isInheritedShapeId(shapeId: string): boolean {
  return shapeId.startsWith('layout:') || shapeId.startsWith('master:');
}
