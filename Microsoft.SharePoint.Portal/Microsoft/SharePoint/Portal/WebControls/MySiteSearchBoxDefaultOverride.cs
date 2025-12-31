using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class MySiteSearchBoxDefaultOverride : SPControl
{
	private int m_DefaultId = 1001;

	public int DefaultId
	{
		get
		{
			return m_DefaultId;
		}
		set
		{
			m_DefaultId = value;
		}
	}

	private SearchBoxScriptWebPart int_FindSearchBoxWebPart(string contentPlaceHolderName)
	{
		SearchBoxScriptWebPart searchBoxScriptWebPart = null;
		if (Page.Master.FindControl(contentPlaceHolderName) is ContentPlaceHolder contentPlaceHolder)
		{
			searchBoxScriptWebPart = contentPlaceHolder.FindControl("searchInputBox") as SearchBoxScriptWebPart;
			if (searchBoxScriptWebPart == null)
			{
				searchBoxScriptWebPart = contentPlaceHolder.FindControl("SmallInputSearchBox1") as SearchBoxScriptWebPart;
			}
		}
		return searchBoxScriptWebPart;
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SearchBoxScriptWebPart searchBoxScriptWebPart = int_FindSearchBoxWebPart("PlaceHolderMain");
		if (searchBoxScriptWebPart == null)
		{
			searchBoxScriptWebPart = int_FindSearchBoxWebPart("PlaceHolderSearchArea");
		}
		if (searchBoxScriptWebPart != null)
		{
			searchBoxScriptWebPart.DefaultDropdownNodeId = DefaultId;
			UserProfile userProfile = MySiteUserControlHelpers.GetUserProfile();
			if (userProfile != null && userProfile.PersonalSiteCapabilities.HasFlag(PersonalSiteCapabilities.Guest))
			{
				searchBoxScriptWebPart.Visible = false;
			}
		}
	}
}
