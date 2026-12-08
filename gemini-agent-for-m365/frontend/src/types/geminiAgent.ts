export type HostApp = 'excel' | 'powerpoint' | 'word' | 'outlook';
export type ProviderMode = 'gemini_enterprise' | 'gemini_agent' | 'gemini_api' | 'local_sandbox';
export type ActionStatus = 'pending' | 'applied' | 'reverted' | 'dismissed';
export type ExecutionMode = 'step_by_step' | 'automatic';
export type SharingScope = 'private' | 'team_acl';

export interface Citation {
  label: string;
  app: HostApp | 'document' | 'connector';
  ref: string;
  snippet: string;
}

export interface CellReadProvenance {
  workbook?: string;
  sheet?: string;
  ref: string;
  purpose: string;
  snippet?: string;
}

export interface ProposedAction {
  id: string;
  app: HostApp;
  action_type:
    | 'excel_update_cells'
    | 'excel_write_formulas'
    | 'excel_audit_formulas'
    | 'excel_cross_workbook_sync'
    | 'excel_create_chart'
    | 'excel_create_pivot'
    | 'excel_format_range'
    | 'excel_manage_sheets'
    | 'word_tracked_edit'
    | 'word_comment_reply'
    | 'word_insert_table'
    | 'powerpoint_update_slide'
    | 'powerpoint_add_slide'
    | 'powerpoint_insert_table'
    | 'powerpoint_manage_slides'
    | 'powerpoint_set_notes'
    | 'outlook_draft_reply'
    | 'outlook_schedule_meeting'
    | 'cross_app_sync';
  title: string;
  summary: string;
  review_badge: string;
  status: ActionStatus;
  auto_applicable?: boolean;
  payload: Record<string, any>;
}

export interface HarnessStep {
  stage: string;
  label: string;
  status: 'done' | 'running' | 'skipped';
  detail: string;
}

export interface QACheck {
  dimension: string;
  status: 'PASS' | 'WARN' | 'INFO';
  telemetry: string;
}

export interface OfficeContextSnapshot {
  host_app: HostApp;
  workbook_id?: string;
  file_name: string;
  active_view: string;
  selection: string;
  summary: string;
  data: Record<string, any>;
}

export interface GeminiAgentMessage {
  id: string;
  session_id: string;
  role: 'user' | 'assistant' | 'system';
  host_app: HostApp;
  content: string;
  skill_used?: string | null;
  provider_used?: string | null;
  execution_mode?: ExecutionMode;
  created_at: string;
  citations: Citation[];
  cells_read?: CellReadProvenance[];
  actions: ProposedAction[];
  harness_trace: HarnessStep[];
  qa_certificate: QACheck[];
}

export interface UploadedDocument {
  id: string;
  session_id: string;
  filename: string;
  content_type: string;
  size_bytes: number;
  uploaded_from: HostApp;
  extracted_text: string;
  summary: string;
  created_at: string;
}

export interface SkillDefinition {
  name: string;
  title: string;
  category: string;
  apps: HostApp[];
  slash_command: string;
  description: string;
  instructions: string;
  is_custom: boolean;
  scope?: 'org' | 'personal';
  owner_user_id?: string;
}

export interface ConnectorState {
  id: string;
  name: string;
  category: string;
  description: string;
  enabled: boolean;
  status: 'connected' | 'ready' | 'needs_config';
  details: string;
}

export interface ProviderSettings {
  provider: ProviderMode;
  model: string;
  gemini_api_key: string;
  gemini_api_key_configured?: boolean;
  gcp_project: string;
  gcp_project_number?: string;
  gcp_location: string;
  gemini_agent_id?: string;
  discovery_engine_id: string;
  discovery_location: string;
  gemini_enterprise_agent_id?: string;
  auth_mode?: string;
  zero_data_retention: boolean;
  require_human_approval: boolean;
  execution_mode?: ExecutionMode;
}

export interface GeminiAgentStatus {
  connected: boolean;
  provider?: string;
  project: string;
  project_number?: string;
  location: string;
  engine_id?: string;
  agent_id: string;
  display_name?: string;
  stream_assist_endpoint?: string;
  auth_mode?: string;
  error?: string;
}

export interface WorkbookContextInfo {
  workbook_id: string;
  file_name: string;
  active_sheet: string;
  selection: string;
  summary: string;
  updated_at: string;
}

export interface SessionInfo {
  id: string;
  title: string;
  owner_user_id?: string;
  sharing_scope?: SharingScope;
  shared_with_users?: string[];
  shared_metrics: Record<string, any>;
  created_at: string;
  updated_at: string;
  message_count: number;
}

export interface AuditEvent {
  id: string;
  session_id: string;
  host_app: HostApp;
  event_type: string;
  summary: string;
  metadata: Record<string, any>;
  created_at: string;
}

// Simulator State Models
export interface ExcelCell {
  addr: string;
  value: string | number | boolean | null;
  display: string;
  formula: string | null;
  numFmt: string;
  isInput: boolean;
  highlighted?: 'changed' | 'audited' | null;
  previousDisplay?: string;
}

export interface ExcelSheet {
  name: string;
  rowCount: number;
  colCount: number;
  rows: ExcelCell[][];
}

export interface ExcelWorkbookState {
  fileName: string;
  sourcePath: string;
  isRealWorkspaceFile: boolean;
  allSheetNames: string[];
  totalWorkbookSheets: number;
  formulaCount: number;
  errorCells: string[];
  activeSheet: string;
  selectedCell: string;
  sheets: ExcelSheet[];
}

export interface SlideKPI {
  label: string;
  value: string;
  delta: string;
  source: string;
}

export interface SlideSpec {
  id: string;
  index: number;
  layout: string;
  eyebrow: string;
  headline: string;
  subtitle: string;
  kpis: SlideKPI[];
  bullets: string[];
  table: { headers: string[]; rows: string[][] } | null;
  chart: {
    title: string;
    type: string;
    series: { label: string; primary: number; secondary: number }[];
  } | null;
  speakerNotes: string;
  themeAccent: string;
}

export interface PowerPointDeck {
  id: string;
  fileName: string;
  templateName: string;
  slides: SlideSpec[];
}

export interface PowerPointState {
  activeDeckId: string;
  decks: Record<string, PowerPointDeck>;
}

export interface WordRevision {
  id: string;
  deletedText: string;
  insertedText: string;
  rationale: string;
  status: 'pending' | 'accepted' | 'rejected';
  timestamp: string;
}

export interface WordSection {
  id: string;
  style: string;
  number: string;
  heading: string;
  text: string;
  revisions: WordRevision[];
}

export interface WordComment {
  id: string;
  sectionId: string;
  author: string;
  role: string;
  timestamp: string;
  text: string;
  resolved: boolean;
  replies: { id: string; author: string; text: string; timestamp: string }[];
}

export interface WordDocState {
  fileName: string;
  templateStyle: string;
  trackChangesEnabled: boolean;
  sections: WordSection[];
  comments: WordComment[];
}

export interface OutlookEmail {
  id: string;
  fromName: string;
  fromEmail: string;
  to: string[];
  subject: string;
  receivedAt: string;
  unread: boolean;
  priority: 'high' | 'medium' | 'normal' | 'low';
  attachments: string[];
  body: string;
}

export interface OutlookDraft {
  id: string;
  kind: 'reply' | 'meeting';
  to: string[];
  cc?: string[];
  subject: string;
  body: string;
  selectedSlot?: string;
  recommendedSlots?: { label: string; status: string }[];
  location?: string;
  status: 'draft' | 'sent';
}

export interface OutlookState {
  userEmail: string;
  userName: string;
  emails: OutlookEmail[];
  calendarAttendees: { name: string; email: string; busy: string[] }[];
  drafts: OutlookDraft[];
  meetingDrafts: OutlookDraft[];
}

export interface WorkspaceBootstrap {
  excel: ExcelWorkbookState;
  powerpoint: PowerPointState;
  word: WordDocState;
  outlook: OutlookState;
}
