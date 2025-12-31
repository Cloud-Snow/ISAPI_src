using System.ComponentModel;
using System.Drawing;
using System.Security.Permissions;
using System.Workflow.Activities;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Workflow;

[Category("Office Workflow")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[ToolboxBitmap(typeof(SequenceActivity), "Resources.Task.bmp")]
[ToolboxItem(false)]
public sealed class ExpirationTask : SequenceActivity
{
}
