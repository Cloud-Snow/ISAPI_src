using System;
using System.Security.Permissions;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.MobileControls;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class MobileProfilePropertyRichValue : Panel
{
	private string m_strPropName;

	private int m_visibleWeight;

	public override int VisibleWeight
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (m_visibleWeight == 0)
			{
				return base.VisibleWeight;
			}
			return m_visibleWeight;
		}
	}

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

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		string valueProperty = MobileProfileProperty.GetValueProperty(Page, m_strPropName);
		if (string.IsNullOrEmpty(valueProperty))
		{
			Visible = false;
			return;
		}
		TextViewRender textViewRender = new TextViewRender();
		textViewRender.Text = valueProperty;
		valueProperty = textViewRender.RenderMarkup(base.MobilePage);
		if (string.IsNullOrEmpty(valueProperty))
		{
			Visible = false;
			return;
		}
		bool flag = false;
		if (valueProperty.Length > 256)
		{
			valueProperty = valueProperty.Substring(0, 256);
			flag = true;
		}
		SPMobileTextView sPMobileTextView = new SPMobileTextView();
		sPMobileTextView.Text = valueProperty;
		Controls.Add(sPMobileTextView);
		if (flag)
		{
			SPMobileLabel sPMobileLabel = new SPMobileLabel();
			sPMobileLabel.Text = SPResource.GetString("MobileEllipsisSymbol");
			Controls.Add(sPMobileLabel);
		}
		m_visibleWeight = valueProperty.Length;
	}
}
