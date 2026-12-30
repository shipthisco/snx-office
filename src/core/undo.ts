/** A command-based undo stack. Consecutive commands with the same mergeKey within mergeMs merge (e.g. typing). */
export interface UndoCommand {
  undo(): void;
  redo(): void;
  label?: string;
  mergeKey?: string;
}

interface Step {
  cmd: UndoCommand[];
  at: number;
  key?: string;
}

export class UndoManager {
  private done: Step[] = [];
  private undone: Step[] = [];
  /** The newest step the limit dropped: it stays applied. */
  private dropped: Step | undefined;
  /** The last step in the saved state; undefined while that is the state opened. */
  private saved: Step | undefined;
  private group: UndoCommand[] | null = null;

  constructor(private limit = 500, private mergeMs = 800, private now: () => number = () => performance.now()) {}

  /** Record a command that has already been applied. */
  push(cmd: UndoCommand): void {
    if (this.group) {
      this.group.push(cmd);
      return;
    }
    const t = this.now();
    const last = this.done[this.done.length - 1];
    if (cmd.mergeKey && last && last.key === cmd.mergeKey && t - last.at < this.mergeMs) {
      last.cmd.push(cmd);
      last.at = t;
    } else {
      this.done.push({ cmd: [cmd], at: t, key: cmd.mergeKey });
      if (this.done.length > this.limit) this.dropped = this.done.shift();
    }
    this.undone = [];
  }

  /** Group every push inside fn into one undo step. */
  transact(fn: () => void): void {
    if (this.group) return fn();
    this.group = [];
    try {
      fn();
    } finally {
      const g = this.group;
      this.group = null;
      if (g.length) {
        this.done.push({ cmd: g, at: this.now() });
        this.undone = [];
      }
    }
  }

  undo(): boolean {
    const e = this.done.pop();
    if (!e) return false;
    for (let i = e.cmd.length - 1; i >= 0; i--) e.cmd[i].undo();
    this.undone.push(e);
    return true;
  }

  redo(): boolean {
    const e = this.undone.pop();
    if (!e) return false;
    for (const c of e.cmd) c.redo();
    this.done.push(e);
    return true;
  }

  canUndo(): boolean {
    return this.done.length > 0;
  }
  canRedo(): boolean {
    return this.undone.length > 0;
  }

  /** What is typed next is a step of its own, so that undo comes back to the saved state. */
  markSaved(): void {
    this.saved = this.done[this.done.length - 1] ?? this.dropped;
    if (this.saved) this.saved.key = undefined;
  }
  isSaved(): boolean {
    return (this.done[this.done.length - 1] ?? this.dropped) === this.saved;
  }

  clear(): void {
    this.done = [];
    this.undone = [];
    this.dropped = undefined;
    this.saved = undefined;
  }
}
