using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Represents a refine search link on the Web control.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This control is obsolete.  Please use Microsoft.Office.Server.Search.WebControls.PeopleRefinementWebPart instead.")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class RefineLink : Control, INamingContainer
{
	private RefineLinkModes _Modes;

	/// <summary>Gets or sets the mode for the <see cref="T:Microsoft.Office.Server.Search.RefineLink" /> Web Part. </summary>
	public RefineLinkModes Mode
	{
		get
		{
			return _Modes;
		}
		set
		{
			_Modes = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.RefineLink" /> class.</summary>
	public RefineLink()
	{
	}
}
