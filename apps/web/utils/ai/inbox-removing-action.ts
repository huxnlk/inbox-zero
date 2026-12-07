import { ActionType } from "@/generated/prisma/enums";

export function isInboxRemovingAction(type: ActionType): boolean {
  return (
    type === ActionType.ARCHIVE ||
    type === ActionType.MOVE_FOLDER ||
    type === ActionType.MARK_SPAM ||
    type === ActionType.DELETE
  );
}
