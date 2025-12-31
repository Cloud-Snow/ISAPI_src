using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.Office.Workflow;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public delegate bool ChangeAllowedCheck(object sender, Guid taskId, SPWorkflowTaskProperties beforeProperties, SPWorkflowTaskProperties afterProperties, string executor, out string reason);
