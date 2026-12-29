You are working on an existing SharePoint Framework (SPFx) solution.

OBJECTIVE
=========
Convert the provided HTML prototype into a production-quality SharePoint Framework solution.

The HTML file in this workspace is the functional and UI reference for the iTicket application.

IMPORTANT:
- Do NOT simply paste the HTML into an SPFx component.
- Do NOT keep the JavaScript demo data or in-memory arrays.
- Rebuild the functionality using proper React + TypeScript + SPFx architecture.
- The existing SPFx project structure, package.json, tsconfig, SPFx version, React version and installed dependencies must be inspected first.
- Do not unnecessarily upgrade or change framework/package versions.
- Reuse the existing SPFx solution structure where appropriate.
- Preserve the visual appearance, layout, UX and functionality of the HTML prototype as closely as practical.
- Replace all demo/in-memory data operations with SharePoint operations.

SOURCE OF TRUTH
===============
Use the HTML file in the workspace as the primary reference for:
1. UI layout
2. User interactions
3. Ticket fields
4. Ticket creation
5. Ticket editing
6. Cascading classification
7. Team routing
8. Assignment
9. Status changes
10. Comments
11. Timeline/history
12. Attachments
13. Critical flag
14. Notification preference
15. Reopen functionality
16. Reject reason validation
17. Search/filtering
18. Ticket list/grid behavior
19. Empty/loading/error states

Do not remove functionality that exists in the HTML unless it is technically incompatible with SPFx. If something must change because of SharePoint architecture, implement the closest production-ready equivalent.

SHAREPOINT BACKEND
==================
The application will use the following SharePoint lists.

1. iTicket Tickets
2. iTicket Routing Configuration
3. iTicket Teams
4. iTicket Team Members
5. iTicket Comments
6. iTicket History
7. iTicket Automation Control

The SharePoint list names should NOT be hard-coded throughout the application.

Create a centralized configuration/constants mechanism for SharePoint list names.

Example concept:

IITicketListNames
- Tickets
- RoutingConfiguration
- Teams
- TeamMembers
- Comments
- History
- AutomationControl

Use the actual SharePoint list names provided above.

DO NOT create a new database.
DO NOT use localStorage as the application database.
DO NOT use hard-coded demo ticket data in production code.

ARCHITECTURE
============
Implement a clean layered architecture.

Recommended structure:

src/
  webparts/
    iTicket/
      components/
        iTicket/
        TicketList/
        TicketRow/
        TicketDetails/
        NewTicket/
        TicketFilters/
        TicketSearch/
        Comments/
        Timeline/
        Attachments/
        Classification/
        common/

      interfaces/
        ITicket.ts
        IRoutingConfiguration.ts
        ITeam.ts
        ITeamMember.ts
        ITicketComment.ts
        ITicketHistory.ts
        IAutomationControl.ts
        ISharePointResponse.ts

      services/
        SharePoint/
          TicketService.ts
          RoutingConfigurationService.ts
          TeamService.ts
          TeamMemberService.ts
          CommentService.ts
          HistoryService.ts
          AutomationControlService.ts
          SharePointService.ts

      hooks/
        useTickets.ts
        useTicket.ts
        useRoutingConfiguration.ts
        useTeams.ts
        useTeamMembers.ts
        useComments.ts
        useTicketHistory.ts

      utils/
        ticketUtils.ts
        validationUtils.ts
        dateUtils.ts
        permissionUtils.ts
        errorUtils.ts

      constants/
        ListNames.ts
        TicketConstants.ts
        StatusConstants.ts

      models/
        optional domain models if needed

      styles/
        iTicket.module.scss
        component-specific SCSS modules where appropriate

      state/
        optional state management only if justified

      IIticketProps.ts
      Iticket.tsx

Follow the existing SPFx project's conventions if a different but equally clean structure already exists.

SEPARATION OF RESPONSIBILITIES
==============================
Strictly separate:

1. UI components
2. Interfaces/models
3. SharePoint data operations
4. Business logic
5. Utility functions
6. Constants/configuration
7. Permissions
8. Error handling

React components must NOT contain large SharePoint REST/PnPjs queries.

Do not put SharePoint CRUD logic directly inside JSX components.

Example:

Component
   ↓
Custom Hook
   ↓
Service
   ↓
SharePoint/PnPjs
   ↓
SharePoint List

DATA ACCESS LAYER
=================
Use the SharePoint technology already used/approved by the existing project.

If PnPjs is already installed, use PnPjs.

If PnPjs is not installed, inspect the existing dependencies and SPFx version before adding anything.

Do not introduce unnecessary libraries.

Create reusable services for:

TicketService
- getTickets()
- getTicketById()
- createTicket()
- updateTicket()
- updateTicketStatus()
- assignTicket()
- reopenTicket()
- rejectTicket()
- searchTickets()
- filterTickets()

RoutingConfigurationService
- getRoutingConfigurations()
- getCategories()
- getPlatforms()
- resolveTeam()

TeamService
- getTeams()
- getTeamByName()

TeamMemberService
- getTeamMembers()
- getMembersByTeam()
- getCurrentUserMembership()
- getAssignableUsers()

CommentService
- getComments(ticketId)
- addComment(ticketId, comment)

HistoryService
- getHistory(ticketId)
- addHistoryEntry(...)

AutomationControlService
- getAutomationRecords(ticketId)
- createAutomationRecord()
- updateAutomationRecord()
- cancelWaitingAutomation()

Do not implement methods that are unnecessary, but maintain clean service boundaries.

INTERFACES
==========
Create strongly typed TypeScript interfaces for every SharePoint entity.

At minimum:

ITicket

Fields should represent:
- id
- title
- description
- requestType
- category
- platform
- assignedTeam
- requester
- requesterEmail
- status
- treatedBy
- startDate
- dueDate
- critical
- notifyOnTreatmentStart
- rejectReason
- completedDate
- closedDate
- reopenedDate
- autoCloseDate
- created
- modified

IRoutingConfiguration

Fields:
- id
- title
- requestType
- category
- platform
- team
- active
- sortOrder
- description

ITeam

Fields:
- id
- title
- teamCode
- teamEmail
- sharePointGroupName
- teamsTeamId
- teamsChannelId
- teamsChannelUrl
- managerEmail
- escalationEmail
- active

ITeamMember

Fields:
- id
- title
- user
- email
- team
- role
- canTreatTickets
- canAssignTickets
- active

ITicketComment

Fields:
- id
- title
- ticketId
- comment
- commentedBy
- commentedDate
- isInternal
- active

ITicketHistory

Fields:
- id
- title
- ticketId
- actionType
- description
- performedBy
- performedDate
- oldValue
- newValue
- source
- flowRunId

IAutomationControl

Fields:
- id
- title
- ticketId
- flowType
- flowStatus
- flowRunId
- waitingFor
- startedDate
- completedDate
- cancelledDate
- cancelledReason
- assignedUser
- retryCount
- lastActionDate

Use appropriate SharePoint field mapping.

Do not use "any" unless there is a genuine technical reason.

SHAREPOINT LIST MAPPING
=======================
Use these lists exactly:

iTicket Tickets
----------------
Title
RequestType
Category
Platform
AssignedTeam
Requester
RequesterEmail
Status
TreatedBy
StartDate
DueDate
Critical
NotifyOnTreatmentStart
RejectReason
CompletedDate
ClosedDate
ReopenedDate
AutoCloseDate

iTicket Routing Configuration
-----------------------------
Title
RequestType
Category
Platform
Team
Active
SortOrder
Description

iTicket Teams
-------------
Title
TeamCode
TeamEmail
SharePointGroupName
TeamsTeamId
TeamsChannelId
TeamsChannelUrl
ManagerEmail
EscalationEmail
Active

iTicket Team Members
--------------------
Title
User
Email
Team
Role
CanTreatTickets
CanAssignTickets
Active

iTicket Comments
----------------
Title
TicketID
Comment
CommentedBy
CommentedDate
IsInternal
Active

iTicket History
---------------
Title
TicketID
ActionType
Description
PerformedBy
PerformedDate
OldValue
NewValue
Source
FlowRunId

iTicket Automation Control
--------------------------
Title
TicketID
FlowType
FlowStatus
FlowRunId
WaitingFor
StartedDate
CompletedDate
CancelledDate
CancelledReason
AssignedUser
RetryCount
LastActionDate

IMPORTANT SHAREPOINT RULE
=========================
Do not assume SharePoint internal field names are identical to display names.

Where necessary, centralize internal field names and verify them against the actual SharePoint list configuration.

Do not scatter field-name strings throughout components.

CLASSIFICATION / CASCADING DROPDOWNS
====================================
The HTML currently implements:

Request Type
      ↓
Category
      ↓
Platform
      ↓
Team

Implement this dynamically from:

iTicket Routing Configuration

Do NOT hard-code:

Request
Issue
Install
Permissions
Hardware
SharePoint
M3
etc.

The component should load routing configuration from SharePoint.

When Request Type changes:
- load/filter valid Categories.

When Category changes:
- load/filter valid Platforms.

When Platform changes:
- resolve the corresponding Team.

Display the selected team to the user before submission.

Do not allow submission until the mandatory classification values are selected.

TICKET CREATION
===============
When a user creates a ticket:

1. Validate mandatory fields.
2. Resolve team using Routing Configuration.
3. Create the ticket in iTicket Tickets.
4. Store the current SharePoint user as Requester.
5. Set initial Status = New.
6. Store Critical value.
7. Store NotifyOnTreatmentStart value.
8. Store StartDate/DueDate.
9. Upload attachments to the SharePoint ticket item.
10. Create an entry in iTicket History:
   "Ticket created"
11. Create another history entry for automatic routing:
   "Auto-routed to team <team>"
12. Refresh the ticket list.
13. Display an appropriate success/error message.

Do not maintain a client-side ticket array as the source of truth.

TICKET DETAILS / EDITING
========================
When a ticket is opened:

Load:
- Ticket
- Comments
- History
- Attachments
- Team information
- Relevant team members

Do not embed comments or history into the Ticket object unless required for UI state.

Use separate SharePoint queries/services.

STATUS MANAGEMENT
=================
Support the statuses used by the prototype:

New
In Progress
Waiting
Closed
Rejected

Implement status transitions through business logic instead of allowing arbitrary changes.

When status changes:
- update the Ticket
- create a History record
- record old value
- record new value
- record user
- record timestamp

REJECTED STATUS
===============
If the user changes status to Rejected:

RejectReason is mandatory.

Do not save the ticket when the reason is empty.

Create a History record containing the rejection action.

ASSIGNMENT
==========
Support:

- Assign to me
- Manager/manual assignment
- Team-member assignment

When a user assigns the ticket to themselves:
- set TreatedBy to current user
- if Status = New, change it to In Progress
- record the assignment in History

The Treated By field should only be available to users who have appropriate permissions.

Do not simply hide the UI and assume that is security.

Where appropriate, validate permissions/business rules before allowing the update.

COMMENTS
========
Comments must be stored in:

iTicket Comments

When adding a comment:
- create a SharePoint item
- associate it with TicketID
- store current user
- store timestamp
- refresh comments
- create a History record if appropriate

Do not store all comments in a multiline Ticket column.

TIMELINE / HISTORY
==================
Timeline must be loaded from:

iTicket History

Examples:
- Ticket created
- Auto-routed
- Assigned
- Status changed
- Reopened
- Rejected
- Notification sent
- Auto closed
- Escalated

Do not construct fake timeline entries in the UI.

The UI should display actual SharePoint history.

ATTACHMENTS
===========
Use SharePoint list item attachments for the initial implementation.

Support:
- upload
- display
- open/download where permitted
- add attachments when editing

Do not create a separate attachment list unless the existing project requirements require it.

SEARCH AND FILTERING
====================
Reproduce the HTML prototype's search/filter functionality.

Search should support appropriate ticket fields such as:
- Ticket ID
- Title
- Requester
- Description where practical
- Team

Filters should include the relevant ticket fields/statuses from the prototype.

Use SharePoint-side filtering/querying where practical instead of loading an unnecessarily large number of items into the browser.

Handle pagination/large lists appropriately.

PERMISSIONS
===========
Implement UI permissions based on the current SharePoint user and Team Members configuration.

At minimum distinguish:
- Normal user
- Team member
- Manager
- Admin

Do not treat UI hiding as the only security mechanism.

Before sensitive operations, validate whether the current user is allowed to perform the action.

If SharePoint permissions are expected to enforce security, document the required SharePoint permission configuration.

CURRENT USER
============
Use the SPFx PageContext / SPFx context to determine the current SharePoint user.

Do not hard-code the current user.

Do not use values such as:

const ME = "Uziya Haymi";

The current HTML contains hard-coded demo user data. That must be removed from the production implementation.

LOADING / ERROR / EMPTY STATES
==============================
Every asynchronous operation must have proper:
- loading state
- success state
- error state
- empty state

Do not leave the UI blank while SharePoint operations are executing.

Display user-friendly error messages.

Log useful technical information for troubleshooting without exposing sensitive information.

CONCURRENCY
===========
Consider that multiple users can edit the same ticket.

Do not assume the browser has the latest ticket state.

Before critical updates such as assignment/status changes, retrieve the current SharePoint item state where appropriate and avoid blindly overwriting fields.

Do not overwrite a newer user update with stale client-side state.

PERFORMANCE
===========
Follow SPFx performance best practices.

Avoid:
- unnecessary SharePoint requests
- repeated loading of the same configuration
- requests inside render
- unnecessary React re-renders
- retrieving all columns when only a subset is needed
- retrieving all list items when filtering can be done server-side

Use:
- React hooks appropriately
- memoization only where it provides real benefit
- reusable services
- selective SharePoint fields
- appropriate OData filtering
- batching where it genuinely improves performance

CODE QUALITY
============
Follow production TypeScript standards.

Requirements:
- strict typing
- meaningful names
- no unnecessary "any"
- no duplicated code
- no magic strings
- no hard-coded user names
- no hard-coded ticket data
- no hard-coded team configuration
- no business logic inside JSX
- no SharePoint REST queries directly inside UI components
- reusable functions
- small focused components
- clear interfaces
- async/await
- proper try/catch/finally
- proper error handling
- appropriate comments for non-obvious business rules

Use ESLint/formatting/linting rules already present in the project.

Do not introduce a new coding style if the project already has one.

STYLING
=======
Preserve the HTML prototype's visual design as closely as possible.

Convert the HTML/CSS appropriately into SPFx React components.

Prefer:
- SCSS modules
- component-scoped styles
- reusable CSS classes

Do not create one enormous CSS file if the existing SPFx architecture supports component-specific styles.

Avoid inline styles unless required.

ACCESSIBILITY
=============
Ensure the resulting SPFx UI supports:
- keyboard navigation
- accessible labels
- buttons with meaningful names
- proper form labels
- focus management for dialogs/drawers
- accessible error messages
- appropriate ARIA attributes where required

Do not sacrifice accessibility just to match the HTML prototype.

SECURITY
========
Never expose:
- secrets
- tokens
- passwords
- client secrets
- connection strings

Do not put sensitive configuration into the React bundle.

Use SharePoint/Graph permissions and approved SPFx authentication mechanisms.

POWER AUTOMATE INTEGRATION
===========================
The solution may interact with Power Automate for:
- notification
- assignment waiting logic
- treatment-start notification
- escalation
- auto-close

Do not attempt to implement long-running Power Automate logic entirely in React.

SPFx should update SharePoint data/state.

Power Automate should handle asynchronous workflows.

The iTicket Automation Control list should be used where appropriate to track automation state.

SPECIAL ASSIGNMENT CASE
=======================
There is a business rule where a manager can manually assign a ticket while an assignment automation is waiting for a team member.

The implementation must prevent an old waiting automation from overwriting a newer manual assignment.

Use the Automation Control data/state to identify/cancel/ignore stale automation operations.

Do not implement this as a simple UI-only solution.

CONFIGURATION
=============
Do not hard-code business configuration in React.

Configuration such as:

Request Type
Category
Platform
Team
Team email
Team members
Manager
etc.

must come from SharePoint configuration lists.

The goal is that an administrator can change routing configuration without modifying the SPFx source code.

HTML DEMO DATA
==============
The HTML contains demo data such as:

const tickets = [...]

and hard-coded users/teams.

Treat these only as examples/reference data.

They MUST NOT remain as the production data source.

Remove/replace them with SharePoint services.

IMPLEMENTATION PROCESS
======================
Before writing code:

STEP 1
------
Inspect the entire existing SPFx project.

Identify:
- SPFx version
- React version
- TypeScript version
- existing dependencies
- existing components
- existing services
- existing utilities
- existing styling approach
- existing configuration
- existing package scripts

STEP 2
------
Inspect the HTML reference file completely.

Identify all:
- screens
- controls
- fields
- events
- validation rules
- business rules
- demo data
- UI states

STEP 3
------
Map the HTML functionality to:
- React components
- interfaces
- services
- hooks
- utilities
- SharePoint lists

STEP 4
------
Create/modify the files in a clean layered architecture.

STEP 5
------
Implement SharePoint data access.

STEP 6
------
Implement UI functionality.

STEP 7
------
Implement validation and permissions.

STEP 8
------
Run the project build.

STEP 9
------
Run linting/type checking if configured.

STEP 10
-------
Fix all TypeScript/build/lint errors.

STEP 11
-------
Review the implementation for:
- duplicated code
- hard-coded values
- incorrect SharePoint field names
- unnecessary API calls
- missing error handling
- missing loading states
- permission issues
- accessibility issues

IMPORTANT DEVELOPMENT RULE
==========================
Do not generate everything as one giant file.

Create separate files with clear responsibilities.

For example:

TicketService.ts
must contain Ticket SharePoint operations.

ITicket.ts
must contain Ticket-related interfaces.

TicketDetails.tsx
must contain Ticket Details UI.

Comments.tsx
must contain Comments UI.

CommentService.ts
must contain Comment SharePoint operations.

HistoryService.ts
must contain History SharePoint operations.

Do not mix these responsibilities.

FINAL VALIDATION
================
After implementation:

1. Verify the SPFx project builds successfully.
2. Verify TypeScript compilation.
3. Verify all imports.
4. Verify no demo data remains as the application data source.
5. Verify no hard-coded current user remains.
6. Verify no hard-coded routing configuration remains.
7. Verify SharePoint list names are centralized.
8. Verify SharePoint operations are separated from UI.
9. Verify interfaces are strongly typed.
10. Verify error/loading states.
11. Verify ticket CRUD.
12. Verify routing.
13. Verify assignment.
14. Verify status changes.
15. Verify comments.
16. Verify history.
17. Verify attachments.
18. Verify search/filter.
19. Verify permissions/business rules.
20. Verify the UI remains consistent with the HTML reference.

Do not stop after creating the UI.

The goal is a fully functional SPFx application connected to SharePoint, not a visual conversion of the HTML.

When you encounter an ambiguity:
- first inspect the existing project and HTML;
- prefer the existing project's conventions;
- do not invent unnecessary architecture;
- keep the implementation maintainable and production-ready;
- clearly document any assumption made.