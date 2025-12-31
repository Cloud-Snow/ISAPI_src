using System;
using System.Security.Permissions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class RefinementPreview : LayoutsPageBase
{
	protected override SPBasePermissions RightsRequired => SPBasePermissions.ViewFormPages | SPBasePermissions.Open | SPBasePermissions.ViewPages;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		ScriptLink.RegisterOnDemand(Page, "SP.js", localizable: false);
		ScriptLink.RegisterOnDemand(Page, "SP.UI.Dialog.js", localizable: false);
		ScriptLink.RegisterOnDemand(Page, "Search.Refinementconfiguration.js", localizable: false);
		ScriptLink.RegisterOnDemand(Page, "Search.Refinementconfigurationdialog.js", localizable: false);
		ScriptLink.RegisterScriptAfterUI(Page, "sp.search.js", localizable: false);
		ScriptLink.RegisterScriptAfterUI(Page, "Srch.Resources.resx", localizable: false, defer: true);
		ScriptLink.RegisterScriptAfterUI(Page, "Search.ClientControls.js", localizable: false);
	}
}
