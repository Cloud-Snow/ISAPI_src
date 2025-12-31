using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a clickable control on a Windows SharePoint Services 3.0 mobile page that reloads the current page. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileRefreshNavigation : SPMobileButtonNavigation
{
	private string m_ControlForRefresh;

	private SPMobileListViewIterator m_ListViewIterator;

	/// <summary>Gets or sets the URL of the page that opens when a user clicks the Refresh control, which is the current page itself. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the page containing the control. The default is the URL of the current list.</returns>
	public override string RedirectUrl
	{
		get
		{
			if (string.IsNullOrEmpty(base.RedirectUrl) && ListViewIterator != null)
			{
				SelectionList listViewSelectionListControl = ListViewIterator.ListViewSelectionListControl;
				string value = listViewSelectionListControl.Selection.Value;
				SPView view = List.GetView(new Guid(value));
				string viewUrl = SPMobileUtility.GetViewUrl(List, view);
				base.RedirectUrl = SPMobileUtility.AppendViewModeQueryString(viewUrl, SPMobileUtility.GetViewMode());
			}
			return base.RedirectUrl;
		}
		set
		{
			base.RedirectUrl = value;
		}
	}

	/// <summary>Gets or sets the ID of the control that specifies the current view of the list, so that the same view can be used when the page reloads. </summary>
	/// <returns>A <see cref="T:System.String" /> that is identical to the <see cref="P:System.Web.UI.Control.ID" /> property of the control, usually <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileListViewIterator" />, that specifies which view of the list is being used. </returns>
	public string ControlForRefresh
	{
		get
		{
			return m_ControlForRefresh;
		}
		set
		{
			m_ControlForRefresh = value;
		}
	}

	internal SPMobileListViewIterator ListViewIterator
	{
		get
		{
			if (m_ListViewIterator == null)
			{
				m_ListViewIterator = FindListViewIterator(base.MobilePage);
			}
			return m_ListViewIterator;
		}
	}

	protected override bool DisplayNavigation
	{
		get
		{
			if (ListViewIterator != null)
			{
				return ListViewIterator.ListViewSelectionListControl.Items.Count > 1;
			}
			return false;
		}
	}

	internal SPMobileListViewIterator FindListViewIterator(Control parent)
	{
		Control control = null;
		foreach (Control control2 in parent.Controls)
		{
			if (control2.ID == ControlForRefresh)
			{
				control = control2;
				break;
			}
			if (control2.Controls.Count > 0)
			{
				control = FindListViewIterator(control2);
				if (control != null)
				{
					break;
				}
			}
		}
		return control as SPMobileListViewIterator;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileRefreshNavigation" /> class. </summary>
	public SPMobileRefreshNavigation()
	{
	}
}
