using System;
using System.Security.Permissions;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.MobileControls;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class MobileProfilePropertyEMail : SPMobileLink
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
		string valueProperty = MobileProfileProperty.GetValueProperty(Page, m_strPropName);
		if (string.IsNullOrEmpty(valueProperty))
		{
			Visible = false;
			return;
		}
		base.Text = SPMobileUtility.GetEllipsisString(valueProperty, 256);
		base.NavigateUrl = SPHttpUtility.UrlPathEncode("mailto:" + valueProperty, allowHashParameter: true, encodeUnicodeCharacters: true);
	}
}
