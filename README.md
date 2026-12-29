# Client Onboarding Documents

Sends the welcome pack, checks returned documents, files them in SharePoint and chases what is missing.

Built by Divine Iweajunwa with **Claude Code** and **n8n**.

## How it works

**POST /webhook/quote-accepted** from the CRM when a client accepts a quote: `{ quote_number, site_address, client_name, client_email, client_phone, job_type, client_is_owner }`
- creates the project folder in SharePoint, emails the welcome pack (information pack, contract, site access form) with the list of documents this job type needs, and starts a row in **Onboarding tracker**

**Every 30 minutes:** unread client emails with attachments are matched to a project by quote number or sender
- Claude reads each PDF or photo: which document it is, whether it is signed and dated, whether the address matches, anything missing
- every file is saved in the project folder (accepted ones by document name, others marked CHECK); the client gets a reply with what was received and what is still needed
- when everything is in, the project is marked complete and Teams is told it is ready to schedule
- emails that match no open project are flagged in Outlook and posted to Teams; files Claude could not check go to Teams for a person to review

**Weekdays at 9:** projects still missing documents get a reminder written by Claude every 2 days (checked: every missing document named, no fees or threats); after 3 reminders Teams is asked to call the client.

## Flow

Pink steps start the workflow. Orange steps use AI.

```mermaid
flowchart TD
  n1(["Quote accepted"]):::trigger
  n2(["Every 30 minutes"]):::trigger
  n3(["Every weekday at 9"]):::trigger
  n4(["Run by hand"]):::trigger
  n5["Settings"]
  n6["Create tracker table"]
  n7{"Which event?"}
  n8["Read quote"]
  n9{"Valid quote?"}
  n10["Quote problem"]
  n11["SharePoint: create folder"]
  n12["Pack files"]
  n13{"Folder made?"}
  n14["Folder problem"]
  n15["SharePoint: pack file"]
  n16["Welcome email"]
  n17{"Pack ready?"}
  n18["Outlook: send welcome"]
  n19["Welcome sent"]
  n20["New tracker row"]
  n21["Save tracker"]
  n22["Outlook: new attachments"]
  n23["Open projects"]
  n24["Unmatched emails"]
  n25["Outlook: flag or mark read"]
  n26["Match attachments"]
  n27{"Readable?"}
  n28["Claude: identify document"]:::ai
  n29["Check document"]
  n30["Other file"]
  n31["All attachments"]
  n32["SharePoint: upload"]
  n33["Project updates"]
  n34["Tracker updates"]
  n35["Update tracker"]
  n36["Client replies"]
  n37["Outlook: reply to client"]
  n38["Emails done"]
  n39["Outlook: mark as read"]
  n40["Projects to chase"]
  n41["Chases"]
  n42["Escalations"]
  n43["Claude: write reminder"]:::ai
  n44["Check chase"]
  n45{"Chase OK?"}
  n46["Outlook: send reminder"]
  n47["Reminder sent"]
  n48["Chase held"]
  n49["Chase rows"]
  n50["Teams messages"]
  n51["Teams: post"]
  n1 --> n5
  n2 --> n5
  n3 --> n5
  n4 --> n5
  n5 --> n6
  n6 --> n7
  n7 --> n8
  n7 --> n22
  n7 --> n40
  n8 --> n9
  n9 -->|yes| n11
  n9 -->|no| n10
  n10 --> n50
  n11 --> n12
  n12 --> n13
  n13 -->|yes| n15
  n13 -->|no| n14
  n14 --> n50
  n15 --> n16
  n16 --> n17
  n17 -->|yes| n18
  n17 -->|no| n50
  n18 --> n19
  n19 --> n20
  n19 --> n50
  n20 --> n21
  n22 --> n23
  n23 --> n26
  n23 --> n24
  n24 --> n25
  n24 --> n50
  n26 --> n27
  n27 -->|yes| n28
  n27 -->|no| n30
  n28 --> n29
  n29 --> n31
  n30 --> n31
  n31 --> n32
  n32 --> n33
  n33 --> n34
  n33 --> n36
  n33 --> n38
  n33 --> n50
  n34 --> n35
  n36 --> n37
  n38 --> n39
  n40 --> n41
  n40 --> n42
  n41 --> n43
  n43 --> n44
  n44 --> n45
  n45 -->|yes| n46
  n45 -->|no| n48
  n46 --> n47
  n47 --> n49
  n47 --> n50
  n48 --> n50
  n49 --> n35
  n42 --> n49
  n42 --> n50
  n50 --> n51
  classDef trigger fill:#fde8e4,stroke:#ea4b71,color:#1f1f1f
  classDef ai fill:#f6e7d8,stroke:#d97757,color:#1f1f1f
```

## Connections it needs

| Credential | n8n type | Used by |
| --- | --- | --- |
| Microsoft SharePoint (projects site) | Microsoft SharePoint OAuth2 | SharePoint: create folder, SharePoint: pack file, SharePoint: upload |
| Microsoft Outlook (projects mailbox) | Microsoft Outlook OAuth2 | Outlook: send welcome, Outlook: new attachments, Outlook: flag or mark read, Outlook: reply to client, Outlook: mark as read, Outlook: send reminder |
| Claude API key (x-api-key) | Header Auth | Claude: identify document, Claude: write reminder |
| Microsoft Teams (operations channel) | Microsoft Teams OAuth2 | Teams: post |

## Setup

1. Download [`workflow.json`](workflow.json).
2. In n8n, create a new workflow, open the **⋯** menu and choose **Import from file**.
3. Open each step that is missing a credential and choose your own.
4. Open the **Settings** step and replace the sample company details, ids and limits.
5. Use the **Run by hand** trigger to start it once without waiting for the schedule.
6. Check the results, then switch the workflow on.

**What to prepare:** Outlook, SharePoint and Teams OAuth2, Claude key, SharePoint site id and pack file ids, Teams team and channel id.

The workflow was built on n8n 2.50. It comes switched off, with sample company details and no saved credentials.

## Code and tests

| File | What is in it |
| --- | --- |
| [`workflow.json`](workflow.json) | The importable workflow (51 steps) |
| [`logic.js`](logic.js) | The functions inside the Code steps |
| [`test.js`](test.js) | 5 tests on fictional sample data, with mocked API answers |

```bash
npm install
npm test
```
