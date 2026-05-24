export function getEventTargetElement(event: Event): Element | null {
  return event.target instanceof Element ? event.target : null;
}

export function closestFromEvent<T extends Element = HTMLElement>(
  event: Event,
  selector: string,
): T | null {
  return (getEventTargetElement(event)?.closest(selector) as T | null | undefined) ?? null;
}
