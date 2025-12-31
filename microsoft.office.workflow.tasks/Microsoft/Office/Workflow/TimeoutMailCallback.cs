using System;
using System.Collections.Specialized;
using System.Security.Permissions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.Office.Workflow;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public delegate bool TimeoutMailCallback(Guid taskId, SPWorkflowTaskProperties properties, out SPWeb web, out StringDictionary headers, out string body);
