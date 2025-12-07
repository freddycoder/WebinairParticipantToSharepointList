# Webinair Participant to SharePoint List

A script to retrieve webinar participants from Microsoft Graph API and store them in a SharePoint list.

This can be useful for organizations that want to keep track of webinar attendees in a centralized location. Also work for Teams Shared Channels for scenarios where webinars is organized by two different organizations. https://www.youtube.com/watch?v=rE_QTfkOtnc

Combined with a scheduled task, this script can automate the process of syncing webinar participants to SharePoint.

## Create an EntraID application with required permissions

Name: Teams Webinare Agent
API permissions:
- Microsoft Graph
  - Application permissions
    - OnlineMeetings.Read.All
    - Reports.Read.All
    - Sites.ReadWrite.All
    - User.Read
    - User.Read.All
    - VirtualEventRegistration.Read.All

## Create application access policy to allow access to online meeting reports

Run as administrator in PowerShell:

You need to replace "your-client-id" with the Application (client) ID of your EntraID application, and "user-id" with the user principal name (UPN) or object ID of a user who will be allowed to use the application access policy. You can also choose to grant the policy globally by using the `-Global` parameter.

```powershell
Install-Module -Name MicrosoftTeams -Verbose 
Connect-MicrosoftTeams
New-CsApplicationAccessPolicy -Identity Webinar-Agent-Policy -AppIds "your-client-id" -Description "MS Teams Agent Policy"
Grant-CsApplicationAccessPolicy -PolicyName Webinar-Agent-Policy -Identity "user-id"
Grant-CsApplicationAccessPolicy -PolicyName Webinar-Agent-Policy -Global
```
Source: https://learn.microsoft.com/en-us/graph/cloud-communication-online-meeting-application-access-policy

## List webinar registrations via Microsoft Graph API

https://learn.microsoft.com/en-us/graph/api/virtualeventregistration-list?view=graph-rest-1.0&tabs=http