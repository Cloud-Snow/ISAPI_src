using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.Office.Workflow;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public delegate bool TaskCompleteCheck(object sender, Guid taskId, SPWorkflowTaskProperties creationPtoperties, Hashtable properties, string executor, out string outcome);
