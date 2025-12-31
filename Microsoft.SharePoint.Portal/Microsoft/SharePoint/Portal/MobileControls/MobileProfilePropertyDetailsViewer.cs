using System;
using System.Collections.Specialized;
using System.Security.Permissions;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.MobileControls;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class MobileProfilePropertyDetailsViewer : Panel
{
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

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		MobileProfileProperty.PrepareDetailProperties(Page);
	}

	protected override void OnLoad(EventArgs e)
	{
		StringCollection detailProperties = MobileProfileProperty.GetDetailProperties(Page);
		if (detailProperties.Count == 0)
		{
			Visible = false;
			return;
		}
		StringEnumerator enumerator = detailProperties.GetEnumerator();
		checked
		{
			try
			{
				while (enumerator.MoveNext())
				{
					string current = enumerator.Current;
					TextViewRender textViewRender = new TextViewRender();
					textViewRender.Text = current;
					string text = textViewRender.RenderMarkup(base.MobilePage);
					if (!string.IsNullOrEmpty(text))
					{
						bool flag = false;
						if (text.Length > 256)
						{
							text = text.Substring(0, 256);
							flag = true;
						}
						SPMobileTextView sPMobileTextView = new SPMobileTextView();
						sPMobileTextView.Text = text;
						sPMobileTextView.BreakAfter = !flag;
						Controls.Add(sPMobileTextView);
						if (flag)
						{
							SPMobileLabel sPMobileLabel = new SPMobileLabel();
							sPMobileLabel.Text = SPResource.GetString("MobileEllipsisSymbol");
							Controls.Add(sPMobileLabel);
						}
						m_visibleWeight += text.Length;
					}
				}
			}
			finally
			{
				if (enumerator is IDisposable disposable)
				{
					disposable.Dispose();
				}
			}
		}
	}
}
