using System;
using System.Security.Permissions;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.MobileControls;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class MobileProfilePropertyImage : SPMobileImage
{
	private string m_strPropName;

	public string PropertyName
	{
		get
		{
			return m_strPropName;
		}
		set
		{
			m_strPropName = value;
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		string imageProperty = MobileProfileProperty.GetImageProperty(Page, m_strPropName);
		if (string.IsNullOrEmpty(imageProperty))
		{
			Visible = false;
		}
		else
		{
			base.ImageUrl = UserProfileGlobal.GetMediumThumbnailUrl(imageProperty);
		}
	}
}
