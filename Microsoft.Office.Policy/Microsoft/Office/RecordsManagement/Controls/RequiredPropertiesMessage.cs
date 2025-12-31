using System.Security.Permissions;
using System.Web;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.RecordsManagement.Controls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class RequiredPropertiesMessage : FormComponent
{
	private SPPageStatusSetter PageStatus = new SPPageStatusSetter();

	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return true;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		bool result = false;
		if (!string.IsNullOrEmpty(HttpContext.Current.Request.QueryString.Get("IsDocSet")) && !bool.TryParse(HttpContext.Current.Request.QueryString.Get("IsDocSet"), out result))
		{
			result = false;
		}
		string resourceString = Utility.GetResourceString(PolicyResourceManager.Ids.DropOffZone_SubmitForRouting_RequiredPropertiesTitle);
		string html = (result ? Utility.GetResourceString(PolicyResourceManager.Ids.DropOffZone_SubmitForRouting_DocSet_RequiredPropertiesText) : Utility.GetResourceString(PolicyResourceManager.Ids.DropOffZone_SubmitForRouting_RequiredPropertiesText));
		PageStatus.AddStatus(resourceString, html, SPPageStatusColor.Yellow);
		Controls.Add(PageStatus);
	}
}
