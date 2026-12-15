export class Emitter<Events extends object> {
  private map = new Map<keyof Events, Set<(e: never) => void>>();

  on<K extends keyof Events>(type: K, fn: (e: Events[K]) => void): () => void {
    let set = this.map.get(type);
    if (!set) this.map.set(type, (set = new Set()));
    set.add(fn as (e: never) => void);
    return () => set!.delete(fn as (e: never) => void);
  }

  emit<K extends keyof Events>(type: K, e: Events[K]): void {
    this.map.get(type)?.forEach((fn) => (fn as (e: Events[K]) => void)(e));
  }

  clear(): void {
    this.map.clear();
  }
}
