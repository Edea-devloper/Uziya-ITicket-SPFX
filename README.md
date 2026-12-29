# i-ticket

## Summary

Short summary on functionality and used technologies.

[picture of the solution in action, if possible]

## Used SharePoint Framework Version

![version](https://img.shields.io/badge/version-1.22.2-green.svg)

## Applies to

- [SharePoint Framework](https://aka.ms/spfx)
- [Microsoft 365 tenant](https://docs.microsoft.com/sharepoint/dev/spfx/set-up-your-developer-tenant)

> Get your own free development tenant by subscribing to [Microsoft 365 developer program](http://aka.ms/o365devprogram)

## Prerequisites

> Any special pre-requisites?

## Solution

| Solution    | Author(s)                                               |
| ----------- | ------------------------------------------------------- |
| folder name | Author details (name, company, twitter alias with link) |

## Version history

| Version | Date             | Comments        |
| ------- | ---------------- | --------------- |
| 1.1     | March 10, 2021   | Update comment  |
| 1.0     | January 29, 2021 | Initial release |

## Disclaimer

**THIS CODE IS PROVIDED _AS IS_ WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESS OR IMPLIED, INCLUDING ANY IMPLIED WARRANTIES OF FITNESS FOR A PARTICULAR PURPOSE, MERCHANTABILITY, OR NON-INFRINGEMENT.**

---

## Minimal Path to Awesome

- Clone this repository
- Ensure that you are at the solution folder
- in the command-line run:
  - `npm install -g @rushstack/heft`
  - `npm install`
  - `heft start`

> Include any additional steps as needed.

Other build commands can be listed using `heft --help`.

## Features

Description of the extension that expands upon high-level summary above.

This extension illustrates the following concepts:

- topic 1
- topic 2
- topic 3

## Internal IT Discussion setup

The web part stores internal comments in a separate SharePoint list. Set its
exact title in the `Prop_Settings` configuration list under the key
**Internal comments list title** (the default is `Internal IT Comments`). Create this list before enabling the section and
add the same comment columns used by the configured public comments list
(including the mapped comment text, author, and ticket-reference columns). Add a
multi-select People column with internal name `MentionedUsers` to persist
@mentions.

**Restrict the list's SharePoint permissions to the IT group before using it.**
Break permission inheritance on the list, remove broad site Members/Visitors
access, and grant the IT group the permissions needed to read and add comments.
SharePoint permissions are the security boundary for list/API access; the
`Prop_Settings` value only controls whether the panel is shown in the UI.

Set the `Prop_Settings` key **Internal IT Team Group** to one or more exact
SharePoint group names. Separate multiple groups with `;`, `,` or new lines
(e.g. `IT Support; IT Infrastructure`), or set the row's ValueType to `JSON` and
use an array (e.g. `["IT Support", "IT Infrastructure"]`). Membership in any
listed group shows the tab. If the value is blank or the current user's group
membership cannot be verified, the internal discussion tab is hidden. Group
membership and the list's SharePoint permissions must both be configured.

Email notifications are not yet integrated. Configure an approved,
authenticated notification backend before relying on public or internal
comment alerts; do not put a Flow trigger URL or secret in web-part properties.

> Notice that better pictures and documentation will increase the sample usage and the value you are providing for others. Thanks for your submissions advance.

> Share your web part with others through Microsoft 365 Patterns and Practices program to get visibility and exposure. More details on the community, open-source projects and other activities from http://aka.ms/m365pnp.

## References

- [Getting started with SharePoint Framework](https://docs.microsoft.com/sharepoint/dev/spfx/set-up-your-developer-tenant)
- [Building for Microsoft teams](https://docs.microsoft.com/sharepoint/dev/spfx/build-for-teams-overview)
- [Use Microsoft Graph in your solution](https://docs.microsoft.com/sharepoint/dev/spfx/web-parts/get-started/using-microsoft-graph-apis)
- [Publish SharePoint Framework applications to the Marketplace](https://docs.microsoft.com/sharepoint/dev/spfx/publish-to-marketplace-overview)
- [Microsoft 365 Patterns and Practices](https://aka.ms/m365pnp) - Guidance, tooling, samples and open-source controls for your Microsoft 365 development
- [Heft Documentation](https://heft.rushstack.io/)