using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPGridViewRowAttributeValue : Control
{
	/// <summary>Gets or sets the value representing the name of the object.</summary>
	public string Name
	{
		get
		{
			return ViewState["Name"] as string;
		}
		set
		{
			ViewState["Name"] = value;
		}
	}

	/// <summary>Gets or sets the grid-view row attribute value.</summary>
	public string Value
	{
		get
		{
			return ViewState["Value"] as string;
		}
		set
		{
			ViewState["Value"] = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.SPGridViewRowAttributeValue" /> class.</summary>
	public SPGridViewRowAttributeValue()
	{
	}
}
