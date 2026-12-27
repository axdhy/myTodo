export type Repeat =
  "" | "daily" | "weekdays" | "weekly" | "monthly" | "yearly" | "custom";
export type TaskStatus =
  "notStarted" | "inProgress" | "completed" | "waitingOnOthers" | "deferred";
export interface Step {
  createdAt?: string;
  checkedAt?: string;
  id: string;
  title: string;
  completed: boolean;
}
export interface LinkedResource {
  id: string;
  applicationName: string;
  displayName: string;
  externalId: string;
  webUrl: string;
}
export interface AppExtension {
  id: string;
  extensionName: string;
  data: Record<string, unknown>;
}
export interface Attachment {
  dataUrl: string;
  contentType?: string;
  lastModifiedAt?: string;
  remote?: boolean;
  contentHash?: string;
  id: string;
  name: string;
  size: number;
}
export interface Task {
  sources?: LinkedResource[];
  extensions?: AppExtension[];
  singleValueProperties?: { id: string; value: string }[];
  start?: string;
  status?: TaskStatus;
  importance?: "low" | "normal" | "high";
  recurrence?: Record<string, unknown> | null;
  lastModifiedAt?: string;
  bodyLastModifiedAt?: string;
  hasAttachments?: boolean;
  id: string;
  listId: string;
  title: string;
  completed: boolean;
  important: boolean;
  myDay: string;
  myDayPostponed?: string;
  due: string;
  reminder: string;
  repeat: Repeat;
  repeatEvery?: number;
  repeatUnit?: "day" | "week" | "month" | "year";
  note: string;
  stepNotes?: Record<string, string>;
  steps: Step[];
  attachments: Attachment[];
  categories: string[];
  assignee: string;
  createdAt: string;
  completedAt: string;
  order: number;
}
export interface TodoList {
  isOwner?: boolean;
  isShared?: boolean;
  wellknownListName?: string;
  id: string;
  name: string;
  color: string;
  groupId: string;
  order: number;
  members?: string[];
  owner?: string;
  sharedVersion?: number;
}
export interface Group {
  id: string;
  name: string;
}
export interface Settings {
  dark: boolean;
  confirmDelete: boolean;
  newOnTop: boolean;
  importantOnTop: boolean;
  sound: boolean;
  hideEmpty: boolean;
  showAll: boolean;
  showCompleted: boolean;
  showImportant: boolean;
  showPlanned: boolean;
  showAssigned: boolean;
  dueToday: boolean;
  notifications: boolean;
}
export interface Workspace {
  lists: TodoList[];
  groups: Group[];
  tasks: Task[];
  settings: Settings;
  preferences?: Record<string, ViewPreferences>;
}
export interface ViewPreferences {
  startFilter?: "all" | "ready" | "future";
  grid?: boolean;
  sort?: string;
  reverse?: boolean;
  groupBy?: boolean;
  grouping?: "category" | "due" | "list" | "importance" | "completed";
  color?: string;
  background?: "plain" | "mountains" | "coast" | "dusk";
}
export interface User {
  id: string;
  name: string;
  email: string;
}
export const defaultSettings: Settings = {
  dark: false,
  confirmDelete: true,
  newOnTop: true,
  importantOnTop: false,
  sound: true,
  hideEmpty: false,
  showAll: true,
  showCompleted: true,
  showImportant: true,
  showPlanned: true,
  showAssigned: true,
  dueToday: false,
  notifications: false,
};
