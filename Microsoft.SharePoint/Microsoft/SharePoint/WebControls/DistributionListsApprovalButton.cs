using System;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents the DistributionListsApproval button. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class DistributionListsApprovalButton : ApprovalButton
{
	private string m_command = "Ribbon.ListForm.Display.Manage.DistributionListsApproval";

	[Category("Behavior")]
	[DefaultValue("")]
	public override string RibbonCommand => m_command;

	/// <summary>Handles the Load event.</summary>
	/// <param name="e">An EventArgs value that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (Visible)
		{
			string keyOrValueToEncode = Convert.ToString(base.ItemId, CultureInfo.InvariantCulture);
			base.NavigateUrl = base.Web.GetServerRelativeUrlFromUrl("_admin/dmscmd.aspx?ID=") + SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode) + "&Cmd=Moderate&View=1";
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.DistributionListsApprovalButton" /> class.</summary>
	public DistributionListsApprovalButton()
	{
	}
}
