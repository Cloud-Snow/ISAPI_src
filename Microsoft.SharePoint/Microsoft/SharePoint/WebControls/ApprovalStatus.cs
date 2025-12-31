using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a form component containing the list approval status.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ApprovalStatus : FormComponent
{
	protected override string DefaultTemplateName => "ApprovalStatus";

	public override bool ComponentRequiresPostback => false;

	/// <summary>Gets or sets a value that indicates the visibility status of the ApprovalStatus object.</summary>
	/// <returns>A Boolean value. true for visible; otherwise, false.</returns>
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (base.ItemContext.InSavePostBack)
			{
				return false;
			}
			if (base.ControlMode == SPControlMode.Display && base.List != null && base.List.EnableModeration)
			{
				return base.Visible;
			}
			return false;
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			base.Visible = value;
		}
	}

	/// <summary>Initializes a new instance of the ApprovalStatus object.</summary>
	public ApprovalStatus()
	{
	}
}
