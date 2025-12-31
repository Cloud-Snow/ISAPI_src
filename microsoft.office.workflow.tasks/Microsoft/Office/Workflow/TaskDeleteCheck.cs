using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.Office.Workflow;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public delegate void TaskDeleteCheck(object sender, Guid taskId, SPWorkflowTaskProperties creationProperties, string executor);
