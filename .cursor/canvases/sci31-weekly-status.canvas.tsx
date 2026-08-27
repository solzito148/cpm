import {
  Callout,
  Card,
  CardBody,
  CardHeader,
  Divider,
  Grid,
  H1,
  H2,
  Link,
  Pill,
  Row,
  Stack,
  Stat,
  Table,
  Text,
  UsageBar,
} from "cursor/canvas";

/**
 * SCI-31 weekly status board — Cashflow 2.0 / Cashflow Monitor
 * Live Jira children of SCI-31 only (no SCI-32).
 * Generated: 2026-08-27
 */

const AS_OF = "2026-08-27";
const EPIC = {
  key: "SCI-31",
  summary: "Cashflow Monitor",
  url: "https://aes-digital.atlassian.net/browse/SCI-31",
};
const JQL = "parent = SCI-31 ORDER BY status ASC, priority DESC, key ASC";

type Bucket = "Done" | "In Progress" | "To Do";

type Story = {
  key: string;
  url: string;
  summary: string;
  status: string;
  bucket: Bucket;
  priority: string;
  assignee: string;
  type: string;
  duedate: string | null;
};

const STORIES: Story[] = [
  {
    key: "SCI-34",
    url: "https://aes-digital.atlassian.net/browse/SCI-34",
    summary: "US#5 - Functional Definitions v2.0",
    status: "In Progress",
    bucket: "In Progress",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-08-28",
  },
  {
    key: "SCI-35",
    url: "https://aes-digital.atlassian.net/browse/SCI-35",
    summary: "US#6  - Architecture Design v.2.0",
    status: "In Progress",
    bucket: "In Progress",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-08-28",
  },
  {
    key: "SCI-38",
    url: "https://aes-digital.atlassian.net/browse/SCI-38",
    summary: "US#7 - Implementation of new Procurement Forecasting Base Fiori App",
    status: "In Progress",
    bucket: "In Progress",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-08-28",
  },
  {
    key: "SCI-39",
    url: "https://aes-digital.atlassian.net/browse/SCI-39",
    summary: "US#8 - Implementation of new Z Model of Procurement Forecasting",
    status: "In Progress",
    bucket: "In Progress",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-08-28",
  },
  {
    key: "SCI-73",
    url: "https://aes-digital.atlassian.net/browse/SCI-73",
    summary: "US#9 - Implementation of oData Services",
    status: "In Progress",
    bucket: "In Progress",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-08-28",
  },
  {
    key: "SCI-74",
    url: "https://aes-digital.atlassian.net/browse/SCI-74",
    summary: "US#10 - Procurement Forecasting Monitor - List view",
    status: "In Progress",
    bucket: "In Progress",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-08-28",
  },
  {
    key: "SCI-40",
    url: "https://aes-digital.atlassian.net/browse/SCI-40",
    summary: "CUTOVER",
    status: "To Do",
    bucket: "To Do",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-09-18",
  },
  {
    key: "SCI-41",
    url: "https://aes-digital.atlassian.net/browse/SCI-41",
    summary: "Knowledge Transfer",
    status: "To Do",
    bucket: "To Do",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-09-30",
  },
  {
    key: "SCI-66",
    url: "https://aes-digital.atlassian.net/browse/SCI-66",
    summary: "US#11 - Navigation from List View --> Detail View",
    status: "To Do",
    bucket: "To Do",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-08-07",
  },
  {
    key: "SCI-67",
    url: "https://aes-digital.atlassian.net/browse/SCI-67",
    summary: "US#12 - Implementation of Monthly Forecast",
    status: "To Do",
    bucket: "To Do",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-08-21",
  },
  {
    key: "SCI-68",
    url: "https://aes-digital.atlassian.net/browse/SCI-68",
    summary: "US#13 - Implementation of Remaining Payments by Year; Related Documents",
    status: "To Do",
    bucket: "To Do",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-09-04",
  },
  {
    key: "SCI-69",
    url: "https://aes-digital.atlassian.net/browse/SCI-69",
    summary: "US#14 - Implementation of List view - Provisional Record",
    status: "To Do",
    bucket: "To Do",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-09-18",
  },
  {
    key: "SCI-70",
    url: "https://aes-digital.atlassian.net/browse/SCI-70",
    summary: "US#15 - BW Integration",
    status: "To Do",
    bucket: "To Do",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-10-02",
  },
  {
    key: "SCI-71",
    url: "https://aes-digital.atlassian.net/browse/SCI-71",
    summary: "US#16 - Implementation of the PM View",
    status: "To Do",
    bucket: "To Do",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-10-16",
  },
  {
    key: "SCI-76",
    url: "https://aes-digital.atlassian.net/browse/SCI-76",
    summary: "US#12 - Update Project Monitors, KPI, Create Role for Approval",
    status: "To Do",
    bucket: "To Do",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-08-21",
  },
  {
    key: "SCI-81",
    url: "https://aes-digital.atlassian.net/browse/SCI-81",
    summary: "US#17 - FM Integration",
    status: "To Do",
    bucket: "To Do",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: null,
  },
  {
    key: "SCI-33",
    url: "https://aes-digital.atlassian.net/browse/SCI-33",
    summary: "US#3  - Architecture Design",
    status: "Done",
    bucket: "Done",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-06-26",
  },
  {
    key: "SCI-36",
    url: "https://aes-digital.atlassian.net/browse/SCI-36",
    summary: "US#1 - Mockups of CashFlow 2.0",
    status: "Done",
    bucket: "Done",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-06-12",
  },
  {
    key: "SCI-37",
    url: "https://aes-digital.atlassian.net/browse/SCI-37",
    summary: "US#2 - Functional Definitions",
    status: "Done",
    bucket: "Done",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-06-26",
  },
  {
    key: "SCI-72",
    url: "https://aes-digital.atlassian.net/browse/SCI-72",
    summary: "US#4 - Cashflow 2.0 Mock Ups",
    status: "Done",
    bucket: "Done",
    priority: "Low",
    assignee: "Pablo Bianco",
    type: "Story",
    duedate: "2026-06-26",
  }
];

const DONE = STORIES.filter((s) => s.bucket === "Done").length;
const IN_PROGRESS = STORIES.filter((s) => s.bucket === "In Progress").length;
const TO_DO = STORIES.filter((s) => s.bucket === "To Do").length;
const TOTAL = STORIES.length;
const PCT_DONE = Math.round((DONE / TOTAL) * 100);

function statusPillLabel(bucket: Bucket): string {
  return bucket;
}

function rowToneFor(bucket: Bucket): "success" | "warning" | "info" | "neutral" {
  if (bucket === "Done") return "success";
  if (bucket === "In Progress") return "warning";
  return "info";
}

function dueLabel(due: string | null, bucket?: Bucket): string {
  if (!due) return "—";
  if (bucket === "Done") return due;
  const asOf = new Date(`${AS_OF}T12:00:00Z`);
  const d = new Date(`${due}T12:00:00Z`);
  const days = Math.round((d.getTime() - asOf.getTime()) / 86400000);
  if (days < 0) return `${due} (overdue ${-days}d)`;
  if (days === 0) return `${due} (today)`;
  if (days <= 7) return `${due} (${days}d)`;
  return due;
}

export default function Sci31WeeklyStatus() {
  const ordered = [
    ...STORIES.filter((s) => s.bucket === "In Progress"),
    ...STORIES.filter((s) => s.bucket === "To Do"),
    ...STORIES.filter((s) => s.bucket === "Done"),
  ];

  const rows = ordered.map((s) => [
    <Link href={s.url}>{s.key}</Link>,
    s.summary,
    <Pill active={s.bucket === "In Progress"} size="sm">
      {statusPillLabel(s.bucket)}
    </Pill>,
    s.priority,
    s.assignee,
    dueLabel(s.duedate, s.bucket),
  ]);

  const tones = ordered.map((s) => rowToneFor(s.bucket));

  return (
    <Stack gap={24}>
      <Stack gap={6}>
        <H1>SCI-31 Weekly Status — Cashflow 2.0</H1>
        <Text tone="secondary">
          Epic{" "}
          <Link href={EPIC.url}>
            {EPIC.key} — {EPIC.summary}
          </Link>
          {" · "}
          As of {AS_OF} · Live Jira children only (excludes SCI-32)
        </Text>
      </Stack>

      <H2>Progress Overview</H2>
      <Grid columns={4} gap={16}>
        <Stat value={String(TOTAL)} label="Total stories" />
        <Stat value={String(DONE)} label="Done" tone="success" />
        <Stat value={String(IN_PROGRESS)} label="In Progress" tone="warning" />
        <Stat value={String(TO_DO)} label="To Do" tone="info" />
      </Grid>

      <UsageBar
        total={TOTAL}
        topLeftLabel={`${PCT_DONE}% Done`}
        topRightLabel={`${DONE} Done · ${IN_PROGRESS} In Progress · ${TO_DO} To Do / ${TOTAL}`}
        segments={[
          { id: "done", value: DONE, color: "green" },
          { id: "in-progress", value: IN_PROGRESS, color: "orange" },
          { id: "to-do", value: TO_DO, color: "blue" },
        ]}
      />

      <Callout tone="warning" title="Due soon / overdue">
        SCI-66 (US#11 - Navigation from List View --> Deta) overdue since 2026-08-07 (20d). SCI-67 (US#12 - Implementation of Monthly Forecast) overdue since 2026-08-21 (6d). SCI-76 (US#12 - Update Project Monitors, KPI, Crea) overdue since 2026-08-21 (6d). 6 In Progress stories share due date 2026-08-28 (SCI-34, SCI-35, SCI-38…). Assignee: Pablo Bianco.
      </Callout>

      <Divider />

      <H2>User Story Breakdown</H2>
      <Text tone="secondary" size="small">
        Ordered In Progress → To Do → Done. Status badges map Jira status
        category to Done / In Progress / To Do.
      </Text>
      <Table
        headers={["Key", "Summary", "Status", "Priority", "Assignee", "Due"]}
        rows={rows}
        rowTone={tones}
        striped
        stickyHeader
        columnAlign={["left", "left", "left", "left", "left", "left"]}
      />

      <Card collapsible defaultOpen={false}>
        <CardHeader trailing={<Pill size="sm">Source</Pill>}>
          Source appendix
        </CardHeader>
        <CardBody>
          <Stack gap={8}>
            <Text size="small">
              JQL: <Text as="span">{JQL}</Text>
            </Text>
            <Text size="small" tone="secondary">
              Fields: summary, status, statusCategory, priority, assignee,
              issuetype, updated, duedate, labels, parent. Queried via Atlassian
              MCP on {AS_OF}. Counts: Done {DONE}, In Progress {IN_PROGRESS}, To
              Do {TO_DO}, Total {TOTAL}.
            </Text>
            <Row gap={8}>
              <Pill active size="sm">
                Done {DONE}
              </Pill>
              <Pill active size="sm">
                In Progress {IN_PROGRESS}
              </Pill>
              <Pill size="sm">
                To Do {TO_DO}
              </Pill>
            </Row>
          </Stack>
        </CardBody>
      </Card>
    </Stack>
  );
}
