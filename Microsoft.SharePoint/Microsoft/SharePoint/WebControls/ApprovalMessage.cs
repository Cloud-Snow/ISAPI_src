using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Renders a message that indicates that the list's content-approval property has been set to true.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ApprovalMessage : FormComponent
{
	/// <summary>Gets a value representing the visibility state of the ApprovalMessage object.</summary>
	/// <returns>A Boolean value. true if the message is marked visible; otherwise, false.</returns>
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (base.ControlMode != SPControlMode.Display && base.List != null && base.List.EnableModeration)
			{
				return base.Visible;
			}
			return false;
		}
	}

	public override bool ComponentRequiresPostback => false;

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		if (Visible)
		{
			output.Write(SPHttpUtility.HtmlEncode(SPResource.GetString("FormRequireApproval")) + " <a href='javascript:HelpWindowKey(\"WSSEndUser_ContentApproval\")'>" + SPHttpUtility.HtmlEncode(SPResource.GetString("FormApprovalInfo")) + "</a>");
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.ApprovalMessage" /> class.</summary>
	public ApprovalMessage()
	{
	}
}
