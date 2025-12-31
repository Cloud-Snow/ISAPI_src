using System;
using System.Security.Permissions;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.MobileControls;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class MobileProfilePropertyPhone : Panel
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
		string valueProperty = MobileProfileProperty.GetValueProperty(Page, m_strPropName);
		if (string.IsNullOrEmpty(valueProperty))
		{
			Visible = false;
		}
		else
		{
			PhoneCall phoneCall = new PhoneCall();
			try
			{
				phoneCall.PhoneNumber = valueProperty;
			}
			catch (ArgumentException)
			{
			}
			if (!string.IsNullOrEmpty(phoneCall.PhoneNumber))
			{
				Controls.Add(phoneCall);
			}
			else
			{
				SPMobileLabel sPMobileLabel = new SPMobileLabel();
				sPMobileLabel.Text = SPMobileUtility.GetEllipsisString(valueProperty, 256);
				Controls.Add(sPMobileLabel);
			}
		}
		base.OnPreRender(e);
	}
}
