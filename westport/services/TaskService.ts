import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/site-users/web";

export interface ITask {
  Id?: number;
  Title: string;
  Description: string;
  Priority: "Low" | "Medium" | "High";
  DueDate: string;
  Status: "Not Started" | "In Progress" | "Completed" | "Overdue";
  Assignee: string;        // display name — used in UI
  AssigneeId?: number;     // SP user ID — used when writing to SP
  CreatedBy: string;       // read from built-in Author field — never written
}

const LIST_NAME = "TeamTasks";

export const createTaskService = (sp: SPFI) => ({

  // ─── GET ALL TASKS (Manager) ──────────────────────────────────────────────
  getAllTasks: async (): Promise<ITask[]> => {
    const items = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items
      .select(
        "Id", "Title", "Description", "Priority", "DueDate", "Status",
        "Assignee/Id", "Assignee/Title",
        "Author/Title"          // built-in created-by field
      )
      .expand("Assignee", "Author")
      .orderBy("DueDate", true)();

    return items.map((item: any) => ({
      Id:          item.Id,
      Title:       item.Title,
      Description: item.Description        || '',
      Priority:    item.Priority           || 'Medium',
      DueDate:     item.DueDate            ? item.DueDate.split('T')[0] : '',
      Status:      item.Status             || 'Not Started',
      Assignee:    item.Assignee?.Title    || '',
      AssigneeId:  item.Assignee?.Id       || undefined,
      CreatedBy:   item.Author?.Title      || '',   // ← read from Author
    }));
  },

  // ─── GET MY TASKS (TeamMember) ────────────────────────────────────────────
  getMyTasks: async (): Promise<ITask[]> => {
    const currentUser = await sp.web.currentUser();
    const userId = currentUser.Id;

    const items = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items
      .select(
        "Id", "Title", "Description", "Priority", "DueDate", "Status",
        "Assignee/Id", "Assignee/Title",
        "Author/Title"
      )
      .expand("Assignee", "Author")
      .filter(`AssigneeId eq ${userId}`)
      .orderBy("DueDate", true)();

    return items.map((item: any) => ({
      Id:          item.Id,
      Title:       item.Title,
      Description: item.Description        || '',
      Priority:    item.Priority           || 'Medium',
      DueDate:     item.DueDate            ? item.DueDate.split('T')[0] : '',
      Status:      item.Status             || 'Not Started',
      Assignee:    item.Assignee?.Title    || '',
      AssigneeId:  item.Assignee?.Id       || undefined,
      CreatedBy:   item.Author?.Title      || '',   // ← read from Author
    }));
  },

  // ─── RESOLVE DISPLAY NAME → SP USER ID ───────────────────────────────────
  resolveUserId: async (displayName: string): Promise<number | undefined> => {
    if (!displayName) return undefined;
    try {
      const users = await sp.web.siteUsers
        .filter(`Title eq '${displayName}'`)
        .select("Id", "Title")();
      if (users.length > 0) return users[0].Id;
      return undefined;
    } catch {
      return undefined;
    }
  },

  // ─── CREATE TASK ──────────────────────────────────────────────────────────
  // Author is set automatically by SharePoint — never include it in payload
  createTask: async (task: Omit<ITask, "Id">, assigneeId?: number): Promise<ITask> => {
    const payload: any = {
      Title:       task.Title,
      Description: task.Description,
      Priority:    task.Priority,
      DueDate:     task.DueDate ? new Date(task.DueDate).toISOString() : null,
      Status:      task.Status,
      // CreatedBy / Author intentionally omitted — SP sets it automatically
    };

    if (assigneeId) {
      payload["AssigneeId"] = assigneeId;
    }

    const result = await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.add(payload);

    return {
      ...task,
      Id:         result.Id,
      AssigneeId: assigneeId,
    };
  },

  // ─── UPDATE TASK ──────────────────────────────────────────────────────────
  // Author is read-only in SharePoint — never include it in payload
  updateTask: async (id: number, task: Partial<ITask>, assigneeId?: number): Promise<void> => {
    const payload: any = {
      Title:       task.Title,
      Description: task.Description,
      Priority:    task.Priority,
      DueDate:     task.DueDate ? new Date(task.DueDate).toISOString() : null,
      Status:      task.Status,
      // CreatedBy / Author intentionally omitted — it is read-only
    };

    if (assigneeId) {
      payload["AssigneeId"] = assigneeId;
    } else if (assigneeId === null) {
      payload["AssigneeId"] = null;
    }

    await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.getById(id)
      .update(payload);
  },

  // ─── DELETE TASK ──────────────────────────────────────────────────────────
  deleteTask: async (id: number): Promise<void> => {
    await sp.web.lists
      .getByTitle(LIST_NAME)
      .items.getById(id)
      .delete();
  },

});