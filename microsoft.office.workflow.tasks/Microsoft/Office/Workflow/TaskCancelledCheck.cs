using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.Office.Workflow;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public delegate bool TaskCancelledCheck(object sender, Guid taskId, SPWorkflowTaskProperties creationProperties, out string outcome);
