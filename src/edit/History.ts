import type { EditCommand } from "./EditCommand";

export class History {
  private undoStack: EditCommand[] = [];
  private redoStack: EditCommand[] = [];
  onPersist?: () => void;
  onStackChange?: () => void;

  constructor(private readonly canEdit: () => boolean = () => true) {}

  do(command: EditCommand): void {
    if (!this.canEdit()) return;
    command.do();
    this.undoStack.push(command);
    this.redoStack = [];
    this.onStackChange?.();
  }

  undo(): boolean {
    if (!this.canUndo()) return false;
    const command = this.undoStack.pop()!;
    command.undo();
    this.redoStack.push(command);
    this.notifyPersist(command);
    return true;
  }

  redo(): boolean {
    if (!this.canRedo()) return false;
    const command = this.redoStack.pop()!;
    command.do();
    this.undoStack.push(command);
    this.notifyPersist(command);
    return true;
  }

  private notifyPersist(command: EditCommand): void {
    if (command.persistOnHistory) {
      this.onPersist?.();
    }
  }

  clear(): void {
    this.undoStack = [];
    this.redoStack = [];
  }

  canUndo(): boolean {
    return this.canEdit() && this.undoStack.length > 0 && this.undoStack.at(-1)?.canReplay?.() !== false;
  }

  canRedo(): boolean {
    return this.canEdit() && this.redoStack.length > 0 && this.redoStack.at(-1)?.canReplay?.() !== false;
  }
}
