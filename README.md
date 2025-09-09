# Microsoft 365 Enterprise Platform Cheat Sheet

Comprehensive guide for Microsoft 365 development, administration, and integration covering Power Automate, PowerShell, Graph API, SharePoint, and Teams development in enterprise environments.

---

## Table of Contents
- [Power Automate](#power-automate)
- [PowerShell for M365](#powershell-for-m365)
- [Microsoft Graph API](#microsoft-graph-api)
- [SharePoint Development](#sharepoint-development)
- [Microsoft Teams Development](#microsoft-teams-development)
- [Exchange Online Management](#exchange-online-management)
- [Azure AD Integration](#azure-ad-integration)
- [Security & Compliance](#security--compliance)
- [Performance Optimization](#performance-optimization)
- [Troubleshooting](#troubleshooting)

---

## Power Automate

### Flow Types & Triggers
| Trigger Type | Description | Use Case |
|--------------|-------------|----------|
| `Manual trigger` | User-initiated flow | Ad-hoc processes, approvals |
| `When an item is created` | SharePoint list item creation | Document processing workflows |
| `When an email arrives` | Exchange email trigger | Email processing automation |
| `Recurrence` | Scheduled trigger | Daily reports, maintenance tasks |
| `HTTP request` | Webhook trigger | External system integration |

### Common Actions & Expressions
```javascript
// Get current time
utcNow()

// Format date
formatDateTime(utcNow(), 'yyyy-MM-dd')

// String manipulation
concat('Hello ', variables('userName'))
substring(variables('text'), 0, 10)
replace(variables('text'), 'old', 'new')

// Conditional logic
if(equals(variables('status'), 'Approved'), 'Process', 'Reject')

// Array operations
length(variables('itemArray'))
first(variables('itemArray'))
last(variables('itemArray'))

// JSON operations
json('{"name": "value"}')
string(variables('jsonObject'))
```

### Advanced Flow Patterns
```json
{
  "definition": {
    "$schema": "https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#",
    "actions": {
      "Initialize_variable": {
        "inputs": {
          "variables": [
            {
              "name": "ApprovalStatus",
              "type": "string",
              "value": "Pending"
            }
          ]
        },
        "type": "InitializeVariable"
      },
      "Condition": {
        "actions": {
          "Send_approval_email": {
            "inputs": {
              "body": {
                "Message": {
                  "Body": "Please approve the request",
                  "Subject": "Approval Required",
                  "Importance": "Normal"
                },
                "NotificationUrl": "@{listCallbackUrl()}",
                "Options": [
                  "Approve",
                  "Reject"
                ]
              }
            },
            "type": "ApiConnectionWebhook"
          }
        },
        "expression": {
          "and": [
            {
              "greater": [
                "@variables('RequestAmount')",
                1000
              ]
            }
          ]
        },
        "type": "If"
      }
    }
  }
}
```

### Error Handling in Power Automate
```javascript
// Configure run after settings for error handling
// In each action, set "Configure run after" to include:
// - is successful
// - has failed  
// - is skipped
// - has timed out

// Use Scope actions to group related operations
{
  "Scope_Main_Process": {
    "actions": {
      // Main workflow actions
    },
    "type": "Scope"
  },
  "Scope_Error_Handler": {
    "actions": {
      "Send_error_notification": {
        "inputs": {
          "body": {
            "message": "Error occurred: @{result('Scope_Main_Process')}"
          }
        }
      }
    },
    "runAfter": {
      "Scope_Main_Process": ["Failed", "TimedOut"]
    },
    "type": "Scope"
  }
}
```

## PowerShell for M365

### Connection Management
```powershell
# Connect to various M365 services
Install-Module -Name ExchangeOnlineManagement -Force
Install-Module -Name MicrosoftTeams -Force
Install-Module -Name PnP.PowerShell -Force
Install-Module -Name Microsoft.Graph -Force

# Connect to Exchange Online
Connect-ExchangeOnline -UserPrincipalName admin@contoso.com

# Connect to SharePoint Online
Connect-PnPOnline -Url "https://contoso.sharepoint.com" -Interactive

# Connect to Microsoft Graph
Connect-MgGraph -Scopes "User.Read.All", "Group.ReadWrite.All"

# Connect to Teams
Connect-MicrosoftTeams
```

### User & Group Management
```powershell
# Get all users
$users = Get-MgUser -All | Select-Object DisplayName, UserPrincipalName, Department

# Create new user
$userParams = @{
    DisplayName = "John Doe"
    UserPrincipalName = "john.doe@contoso.com"
    PasswordProfile = @{
        Password = "TempPassword123!"
        ForceChangePasswordNextSignIn = $true
    }
    AccountEnabled = $true
}
New-MgUser @userParams

# Bulk user creation from CSV
$users = Import-Csv "users.csv"
foreach ($user in $users) {
    $userParams = @{
        DisplayName = $user.DisplayName
        UserPrincipalName = $user.UPN
        PasswordProfile = @{
            Password = $user.TempPassword
            ForceChangePasswordNextSignIn = $true
        }
        AccountEnabled = $true
        Department = $user.Department
        JobTitle = $user.JobTitle
    }
    try {
        New-MgUser @userParams
        Write-Host "Created user: $($user.DisplayName)" -ForegroundColor Green
    } catch {
        Write-Error "Failed to create user $($user.DisplayName): $($_.Exception.Message)"
    }
}

# Group management
$groupParams = @{
    DisplayName = "Marketing Team"
    Description = "Marketing department group"
    GroupTypes = @("Unified")
    MailEnabled = $true
    MailNickname = "marketing-team"
    SecurityEnabled = $false
}
$group = New-MgGroup @groupParams

# Add users to group
$members = @("user1@contoso.com", "user2@contoso.com")
foreach ($member in $members) {
    $user = Get-MgUser -Filter "userPrincipalName eq '$member'"
    New-MgGroupMember -GroupId $group.Id -DirectoryObjectId $user.Id
}
```

### SharePoint Administration
```powershell
# Site collection management
$siteParams = @{
    Url = "https://contoso.sharepoint.com/sites/marketing"
    Title = "Marketing Site"
    Template = "STS#3"
    Owner = "admin@contoso.com"
    StorageQuota = 1000
    ResourceQuota = 300
}
New-PnPSite @siteParams

# List management
Connect-PnPOnline -Url "https://contoso.sharepoint.com/sites/marketing" -Interactive

# Create custom list
$list = New-PnPList -Title "Projects" -Template GenericList

# Add fields to list
Add-PnPField -List "Projects" -DisplayName "Project Status" -InternalName "ProjectStatus" -Type Choice -Choices @("Active", "On Hold", "Completed")
Add-PnPField -List "Projects" -DisplayName "Due Date" -InternalName "DueDate" -Type DateTime
Add-PnPField -List "Projects" -DisplayName "Project Manager" -InternalName "ProjectManager" -Type User

# Add items to list
$itemValues = @{
    "Title" = "Website Redesign"
    "ProjectStatus" = "Active"
    "DueDate" = "2024-12-31"
    "ProjectManagerId" = (Get-PnPUser -Identity "pm@contoso.com").Id
}
Add-PnPListItem -List "Projects" -Values $itemValues

# Bulk operations
$projects = Import-Csv "projects.csv"
foreach ($project in $projects) {
    $itemValues = @{
        "Title" = $project.Title
        "ProjectStatus" = $project.Status
        "DueDate" = $project.DueDate
    }
    Add-PnPListItem -List "Projects" -Values $itemValues
}
```

### Exchange Online Management
```powershell
# Mailbox management
Get-Mailbox -RecipientTypeDetails UserMailbox | Select-Object DisplayName, PrimarySmtpAddress, ProhibitSendQuota

# Set mailbox permissions
Add-MailboxPermission -Identity "shared@contoso.com" -User "user@contoso.com" -AccessRights FullAccess -InheritanceType All

# Distribution group management
New-DistributionGroup -Name "All Company" -Type Distribution -Members @("user1@contoso.com", "user2@contoso.com")

# Mail flow rules
$ruleParams = @{
    Name = "External Email Warning"
    FromScope = "NotInOrganization"
    ApplyHtmlDisclaimerText = "This email originated from outside the organization."
    ApplyHtmlDisclaimerLocation = "Prepend"
}
New-TransportRule @ruleParams

# Message trace
$messages = Get-MessageTrace -StartDate (Get-Date).AddDays(-7) -EndDate (Get-Date) -SenderAddress "sender@external.com"
$messages | Select-Object Received, SenderAddress, RecipientAddress, Subject, Status
```

## Microsoft Graph API

### Authentication & Setup
```csharp
// .NET SDK example
using Microsoft.Graph;
using Microsoft.Graph.Auth;
using Microsoft.Identity.Client;

// App-only authentication
var app = ConfidentialClientApplicationBuilder
    .Create("your-client-id")
    .WithClientSecret("your-client-secret")
    .WithAuthority("https://login.microsoftonline.com/your-tenant-id")
    .Build();

var authProvider = new ClientCredentialProvider(app);
var graphClient = new GraphServiceClient(authProvider);

// Delegated authentication
var publicApp = PublicClientApplicationBuilder
    .Create("your-client-id")
    .WithAuthority("https://login.microsoftonline.com/common")
    .WithRedirectUri("http://localhost")
    .Build();

var scopes = new[] { "User.Read", "Mail.Send", "Files.ReadWrite" };
var authResult = await publicApp.AcquireTokenInteractive(scopes).ExecuteAsync();
```

### REST API Examples
```javascript
// JavaScript/Node.js examples

// Get current user
async function getCurrentUser() {
    const response = await fetch('https://graph.microsoft.com/v1.0/me', {
        headers: {
            'Authorization': `Bearer ${accessToken}`,
            'Content-Type': 'application/json'
        }
    });
    return await response.json();
}

// List users with filtering
async function getUsers() {
    const response = await fetch(
        "https://graph.microsoft.com/v1.0/users?$select=displayName,mail,department&$filter=accountEnabled eq true&$top=100",
        {
            headers: {
                'Authorization': `Bearer ${accessToken}`
            }
        }
    );
    return await response.json();
}

// Send email
async function sendEmail(subject, content, recipients) {
    const email = {
        message: {
            subject: subject,
            body: {
                contentType: "HTML",
                content: content
            },
            toRecipients: recipients.map(email => ({
                emailAddress: {
                    address: email
                }
            }))
        }
    };

    const response = await fetch('https://graph.microsoft.com/v1.0/me/sendMail', {
        method: 'POST',
        headers: {
            'Authorization': `Bearer ${accessToken}`,
            'Content-Type': 'application/json'
        },
        body: JSON.stringify(email)
    });
    
    return response.status === 202;
}

// Upload file to SharePoint
async function uploadFileToSharePoint(siteId, fileName, fileContent) {
    const response = await fetch(
        `https://graph.microsoft.com/v1.0/sites/${siteId}/drive/root:/${fileName}:/content`,
        {
            method: 'PUT',
            headers: {
                'Authorization': `Bearer ${accessToken}`,
                'Content-Type': 'application/octet-stream'
            },
            body: fileContent
        }
    );
    return await response.json();
}
```

### Batch Requests
```javascript
// Batch multiple requests for efficiency
async function batchRequests() {
    const batchRequest = {
        requests: [
            {
                id: "1",
                method: "GET",
                url: "/me"
            },
            {
                id: "2", 
                method: "GET",
                url: "/me/messages?$top=5"
            },
            {
                id: "3",
                method: "GET", 
                url: "/me/events?$top=5"
            }
        ]
    };

    const response = await fetch('https://graph.microsoft.com/v1.0/$batch', {
        method: 'POST',
        headers: {
            'Authorization': `Bearer ${accessToken}`,
            'Content-Type': 'application/json'
        },
        body: JSON.stringify(batchRequest)
    });

    return await response.json();
}
```

## SharePoint Development

### SharePoint Framework (SPFx)
```typescript
// SPFx Web Part example
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { MSGraphClient } from '@microsoft/sp-http';

export default class MyWebPart extends BaseClientSideWebPart<IMyWebPartProps> {
  
  public async render(): Promise<void> {
    try {
      const graphClient: MSGraphClient = await this.context.msGraphClientFactory.getClient();
      const users = await graphClient.api('/users').top(10).get();
      
      this.domElement.innerHTML = `
        <div>
          <h2>Recent Users</h2>
          <ul>
            ${users.value.map(user => `<li>${user.displayName} - ${user.mail}</li>`).join('')}
          </ul>
        </div>
      `;
    } catch (error) {
      console.error('Error loading users:', error);
    }
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: "Web Part Settings"
          },
          groups: [
            {
              groupName: "Configuration",
              groupFields: [
                PropertyPaneTextField('title', {
                  label: 'Title'
                }),
                PropertyPaneSlider('maxItems', {
                  label: 'Max Items',
                  min: 1,
                  max: 50,
                  value: 10
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
```

### PnP JS Library
```typescript
// PnP JS examples for SharePoint operations
import { sp } from "@pnp/sp/presets/all";

// Initialize PnP JS
sp.setup({
  spfxContext: this.context
});

// List operations
export class SharePointService {
  
  // Get list items
  public async getListItems(listTitle: string): Promise<any[]> {
    try {
      return await sp.web.lists.getByTitle(listTitle).items
        .select("Title", "Id", "Created", "Author/Title")
        .expand("Author")
        .top(100)
        .get();
    } catch (error) {
      console.error(`Error getting items from ${listTitle}:`, error);
      return [];
    }
  }

  // Add list item
  public async addListItem(listTitle: string, itemData: any): Promise<void> {
    try {
      await sp.web.lists.getByTitle(listTitle).items.add(itemData);
    } catch (error) {
      console.error('Error adding item:', error);
      throw error;
    }
  }

  // Update list item
  public async updateListItem(listTitle: string, itemId: number, itemData: any): Promise<void> {
    try {
      await sp.web.lists.getByTitle(listTitle).items.getById(itemId).update(itemData);
    } catch (error) {
      console.error('Error updating item:', error);
      throw error;
    }
  }

  // File operations
  public async uploadFile(libraryTitle: string, fileName: string, fileContent: ArrayBuffer): Promise<void> {
    try {
      await sp.web.lists.getByTitle(libraryTitle).rootFolder.files.add(fileName, fileContent, true);
    } catch (error) {
      console.error('Error uploading file:', error);
      throw error;
    }
  }

  // Search
  public async searchContent(queryText: string): Promise<any> {
    try {
      return await sp.search({
        Querytext: queryText,
        SelectProperties: ["Title", "Path", "Author", "LastModifiedTime"],
        RowLimit: 50,
        TrimDuplicates: false
      });
    } catch (error) {
      console.error('Error searching:', error);
      return { PrimarySearchResults: [] };
    }
  }
}
```

## Microsoft Teams Development

### Teams Bot Development
```typescript
// Teams Bot using Bot Framework
import { TeamsActivityHandler, CardFactory, MessageFactory } from 'botbuilder';
import { TeamsInfo } from 'botbuilder-teams';

export class TeamsBot extends TeamsActivityHandler {
  constructor() {
    super();

    // Message handler
    this.onMessage(async (context, next) => {
      const text = context.activity.text;
      
      if (text.includes('help')) {
        await this.sendHelpCard(context);
      } else if (text.includes('weather')) {
        await this.sendWeatherInfo(context);
      } else {
        await context.sendActivity(`You said: ${text}`);
      }

      await next();
    });

    // Members added handler
    this.onMembersAdded(async (context, next) => {
      const welcomeText = 'Welcome to the team! Type "help" to see available commands.';
      for (const member of context.activity.membersAdded) {
        if (member.id !== context.activity.recipient.id) {
          await context.sendActivity(MessageFactory.text(welcomeText));
        }
      }
      await next();
    });
  }

  private async sendHelpCard(context: any): Promise<void> {
    const helpCard = CardFactory.adaptiveCard({
      $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
      type: 'AdaptiveCard',
      version: '1.2',
      body: [
        {
          type: 'TextBlock',
          text: 'Available Commands',
          weight: 'Bolder',
          size: 'Medium'
        },
        {
          type: 'TextBlock',
          text: '• weather - Get weather information\n• help - Show this help message',
          wrap: true
        }
      ],
      actions: [
        {
          type: 'Action.Submit',
          title: 'Get Weather',
          data: { command: 'weather' }
        }
      ]
    });

    await context.sendActivity(MessageFactory.attachment(helpCard));
  }

  // Handle adaptive card submissions
  protected async onTeamsCardActionInvoke(context: any): Promise<any> {
    const data = context.activity.value;
    
    if (data.command === 'weather') {
      await this.sendWeatherInfo(context);
    }

    return { statusCode: 200 };
  }
}
```

### Teams Tab Application
```typescript
// Teams Tab with React
import React, { useEffect, useState } from 'react';
import * as microsoftTeams from '@microsoft/teams-js';
import { Provider, Flex, Header, List } from '@fluentui/react-northstar';

interface ITeamMember {
  id: string;
  displayName: string;
  email: string;
}

const TeamsTab: React.FC = () => {
  const [members, setMembers] = useState<ITeamMember[]>([]);
  const [context, setContext] = useState<microsoftTeams.Context>();

  useEffect(() => {
    microsoftTeams.initialize();
    
    microsoftTeams.getContext((ctx) => {
      setContext(ctx);
      loadTeamMembers(ctx);
    });
  }, []);

  const loadTeamMembers = async (ctx: microsoftTeams.Context) => {
    try {
      // Use Graph API to get team members
      const response = await fetch(
        `https://graph.microsoft.com/v1.0/teams/${ctx.teamId}/members`,
        {
          headers: {
            'Authorization': `Bearer ${await getAccessToken()}`
          }
        }
      );
      
      const data = await response.json();
      setMembers(data.value);
    } catch (error) {
      console.error('Error loading team members:', error);
    }
  };

  const getAccessToken = async (): Promise<string> => {
    return new Promise((resolve, reject) => {
      microsoftTeams.authentication.getAuthToken({
        successCallback: resolve,
        failureCallback: reject
      });
    });
  };

  const memberItems = members.map(member => ({
    key: member.id,
    header: member.displayName,
    content: member.email
  }));

  return (
    <Provider>
      <Flex column gap="gap.medium" padding="padding.medium">
        <Header content="Team Members" />
        <List items={memberItems} />
      </Flex>
    </Provider>
  );
};

export default TeamsTab;
```

## Exchange Online Management

### Mail Flow Rules & Policies
```powershell
# Anti-phishing policies
New-AntiPhishPolicy -Name "Executive Protection" -Enabled $true -EnableTargetedUserProtection $true -TargetedUsersToProtect @("ceo@contoso.com", "cfo@contoso.com")

# Safe attachments
New-SafeAttachmentPolicy -Name "Block Malware" -Enable $true -Action Block -Redirect $true -RedirectAddress "security@contoso.com"

# Data Loss Prevention
New-DlpCompliancePolicy -Name "Financial Data Protection" -ExchangeLocation All -Mode Enforce

# Retention policies
New-RetentionCompliancePolicy -Name "Email Retention" -ExchangeLocation All
New-RetentionComplianceRule -Policy "Email Retention" -ContentAge 2555 -ExpirationDateOption DeletedByUser
```

### Mailbox Management Automation
```powershell
# Automated mailbox provisioning
function New-UserMailbox {
    param(
        [Parameter(Mandatory)]
        [string]$DisplayName,
        
        [Parameter(Mandatory)]
        [string]$UserPrincipalName,
        
        [Parameter(Mandatory)]
        [string]$Department,
        
        [string]$Manager
    )
    
    try {
        # Create mailbox
        $mailbox = New-Mailbox -DisplayName $DisplayName -UserPrincipalName $UserPrincipalName -PrimarySmtpAddress $UserPrincipalName
        
        # Set mailbox properties
        Set-Mailbox -Identity $UserPrincipalName -Department $Department -CustomAttribute1 "AutoCreated"
        
        # Apply retention policy
        Set-Mailbox -Identity $UserPrincipalName -RetentionPolicy "Default MRM Policy"
        
        # Set calendar permissions
        Set-MailboxFolderPermission -Identity "$($UserPrincipalName):\Calendar" -User "Default" -AccessRights Reviewer
        
        Write-Host "Successfully created mailbox for $DisplayName" -ForegroundColor Green
        return $mailbox
    } catch {
        Write-Error "Failed to create mailbox for $DisplayName : $($_.Exception.Message)"
    }
}

# Bulk mailbox statistics
$mailboxStats = Get-Mailbox -ResultSize Unlimited | Get-MailboxStatistics | 
    Select-Object DisplayName, TotalItemSize, ItemCount, LastLogonTime |
    Sort-Object TotalItemSize -Descending

$mailboxStats | Export-Csv "MailboxStats.csv" -NoTypeInformation
```

## Azure AD Integration

### Conditional Access Policies
```powershell
# Connect to Azure AD
Connect-AzureAD

# Create conditional access policy
$conditions = New-Object -TypeName Microsoft.Open.MSGraph.Model.ConditionalAccessConditionSet
$conditions.Applications = New-Object -TypeName Microsoft.Open.MSGraph.Model.ConditionalAccessApplicationCondition
$conditions.Applications.IncludeApplications = @("All")
$conditions.Users = New-Object -TypeName Microsoft.Open.MSGraph.Model.ConditionalAccessUserCondition  
$conditions.Users.IncludeGroups = @("group-id-for-executives")

$controls = New-Object -TypeName Microsoft.Open.MSGraph.Model.ConditionalAccessGrantControls
$controls.Operator = "OR"
$controls.BuiltInControls = @("MFA", "CompliantDevice")

New-AzureADMSConditionalAccessPolicy -DisplayName "Executive MFA Policy" -State "Enabled" -Conditions $conditions -GrantControls $controls
```

### Identity Governance
```powershell
# Access reviews
$accessReviewParams = @{
    DisplayName = "Quarterly Admin Review"
    DescriptionForAdmins = "Review admin access quarterly"
    DescriptionForReviewers = "Please review admin access"
    StartDate = (Get-Date).AddDays(1)
    EndDate = (Get-Date).AddDays(30)
    ScopeType = "AllUsers"
    ReviewedEntity = "users"
    Reviewers = @("admin@contoso.com")
}

# Privileged Identity Management
Enable-AzureADMSPrivilegedRoleAssignment -ResourceId "tenant-id" -RoleDefinitionId "role-id" -SubjectId "user-id" -Type "Eligible" -AssignmentDuration "PT8H"
```

## Security & Compliance

### Information Protection
```powershell
# Sensitivity labels
New-Label -Name "Confidential" -DisplayName "Confidential" -Tooltip "Internal company information" -AdvancedSettings @{color="#FF0000"}

# Apply labels automatically
New-AutoSensitivityLabelPolicy -Name "Auto Classify Financial" -Comment "Automatically classify financial documents" -ExchangeLocation All -SharePointLocation All

# Content search
$search = New-ComplianceSearch -Name "Financial Data Search" -ExchangeLocation All -ContentMatchQuery "credit card OR ssn OR social security"
Start-ComplianceSearch -Identity $search.Identity
```

### Audit & Monitoring
```powershell
# Enable audit logging
Set-AdminAuditLogConfig -UnifiedAuditLogIngestionEnabled $true

# Search audit logs
$auditLogs = Search-UnifiedAuditLog -StartDate (Get-Date).AddDays(-30) -EndDate (Get-Date) -Operations "FileAccessed,FileDownloaded" -UserIds "user@contoso.com"

# Security alerts
$alertPolicy = New-ProtectionAlert -Name "Suspicious Email Activity" -Category "ThreatManagement" -Severity "Medium" -NotificationEnabled $true -NotifyUser @("security@contoso.com")
```

## Performance Optimization

### PowerShell Optimization
```powershell
# Use -Filter instead of Where-Object for better performance
# Slow
Get-MgUser -All | Where-Object {$_.Department -eq "Sales"}

# Fast  
Get-MgUser -Filter "department eq 'Sales'"

# Batch operations
$batchSize = 100
$allUsers = Get-MgUser -All
for ($i = 0; $i -lt $allUsers.Count; $i += $batchSize) {
    $batch = $allUsers[$i..($i + $batchSize - 1)]
    # Process batch
    foreach ($user in $batch) {
        # Update user properties
    }
}

# Parallel processing
$users | ForEach-Object -Parallel {
    # Process individual user
    Set-MgUser -UserId $_.Id -Department "Updated Department"
} -ThrottleLimit 10
```

### Graph API Optimization
```javascript
// Use $select to limit returned properties
const users = await graphClient
    .users
    .get({
        $select: ['displayName', 'mail', 'department'],
        $top: 100,
        $filter: "accountEnabled eq true"
    });

// Use $expand for related data in single request
const usersWithManager = await graphClient
    .users
    .get({
        $select: ['displayName', 'mail'],
        $expand: 'manager($select=displayName)',
        $top: 50
    });

// Delta queries for efficient synchronization
let deltaLink = null;
do {
    const response = await graphClient
        .users
        .delta()
        .get(deltaLink ? { $deltatoken: deltaLink } : undefined);
    
    // Process changes
    response.value.forEach(user => {
        console.log(`User changed: ${user.displayName}`);
    });
    
    deltaLink = response['@odata.deltaLink'];
} while (response['@odata.nextLink']);
```

## Troubleshooting

### Common Issues & Solutions
| Issue | Cause | Solution |
|-------|--------|----------|
| `Access Denied` | Insufficient permissions | Check API permissions and consent |
| `Throttling` | Too many requests | Implement retry logic with backoff |
| `Token Expired` | Authentication timeout | Refresh access token |
| `Service Unavailable` | Microsoft service issue | Check service health dashboard |

### Diagnostic Commands
```powershell
# Test connectivity
Test-NetConnection outlook.office365.com -Port 443
Test-NetConnection smtp.office365.com -Port 587

# Check service health
Get-MgServiceAnnouncement
Get-MgServiceAnnouncementIssue

# Validate certificates
Test-NetConnection -ComputerName outlook.office365.com -Port 443 -InformationLevel Detailed

# PowerShell execution policy
Get-ExecutionPolicy -List
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser

# Module troubleshooting
Get-Module -ListAvailable | Where-Object {$_.Name -like "*Graph*"}
Update-Module Microsoft.Graph -Force
```

### Logging & Monitoring
```powershell
# Enable detailed logging
Start-Transcript -Path "C:\Logs\M365-Operations.log" -Append

# Custom logging function
function Write-CustomLog {
    param(
        [Parameter(Mandatory)]
        [string]$Message,
        
        [ValidateSet("INFO", "WARN", "ERROR")]
        [string]$Level = "INFO"
    )
    
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logEntry = "[$timestamp] [$Level] $Message"
    
    Write-Host $logEntry
    Add-Content -Path "C:\Logs\M365-Operations.log" -Value $logEntry
}

# Usage
Write-CustomLog -Message "Starting user provisioning process" -Level "INFO"
try {
    # Operations here
    Write-CustomLog -Message "User created successfully" -Level "INFO"
} catch {
    Write-CustomLog -Message "Error: $($_.Exception.Message)" -Level "ERROR"
}
```

---

## Resources
- [Microsoft 365 Developer Documentation](https://docs.microsoft.com/microsoft-365/developer/)
- [Microsoft Graph Documentation](https://docs.microsoft.com/graph/)
- [Power Platform Documentation](https://docs.microsoft.com/power-platform/)
- [SharePoint Framework Documentation](https://docs.microsoft.com/sharepoint/dev/spfx/sharepoint-framework-overview)
- [Microsoft Teams Developer Platform](https://docs.microsoft.com/microsoftteams/platform/)

---
*Enterprise Microsoft 365 cheat sheet compiled for production environments. Contributions welcome!*