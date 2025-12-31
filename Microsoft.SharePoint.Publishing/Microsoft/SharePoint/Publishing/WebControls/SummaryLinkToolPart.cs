using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Tool part class for the SummaryLinkWebPart.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[CLSCompliant(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SummaryLinkToolPart : ToolPart
{
	private string toolPartTitle = Resources.GetString("SummaryLinkWebpartToolpartTitle");

	private SummaryLinkWebPart summaryLinkWebPart;

	/// <summary>Create a tool pane for the SummaryLink Web Part.</summary>
	public SummaryLinkToolPart()
	{
		base.Init += Init_Hanlder;
	}

	private void Init_Hanlder(object sender, EventArgs e)
	{
		Title = toolPartTitle;
		summaryLinkWebPart = base.ParentToolPane.SelectedWebPart as SummaryLinkWebPart;
		if (summaryLinkWebPart == null)
		{
			throw new SummaryLinkWebPartException(Resources.GetString("WrongWebpartTypeError"));
		}
	}

	/// <summary>Called by the tool pane in order to apply changes to the selected Web Part.</summary>
	[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void ApplyChanges()
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
	}
}
