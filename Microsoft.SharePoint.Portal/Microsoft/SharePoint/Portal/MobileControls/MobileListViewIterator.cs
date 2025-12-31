using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.Office.DocumentManagement.MetadataNavigation;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.MobileControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MobileListViewIterator : SPMobileComponent
{
	[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	internal sealed class ViewNameComparer : IComparer<SPView>
	{
		int IComparer<SPView>.Compare(SPView viewX, SPView viewY)
		{
			if (viewX == null)
			{
				throw new ArgumentNullException("viewX");
			}
			if (viewY == null)
			{
				throw new ArgumentNullException("viewY");
			}
			Comparer comparer = new Comparer(CultureInfo.InvariantCulture);
			return comparer.Compare(viewX.Title, viewY.Title);
		}
	}

	private SPMobileListViewIteratorFormat m_Format = SPMobileListViewIteratorFormat.List;

	private SPView m_firstValidMobileView;

	private SelectionList m_ListViewSelectionListControl;

	private NodeViewSettings m_View;

	protected override string SubControlNumberLimitKey => "mobile_viewnumberlimit";

	protected override string TextLengthLimitKey => "mobile_viewtitlelimit";

	protected override bool IsEllipsisRenderingText => SubControlNumberLimit > 0;

	public SPMobileListViewIteratorFormat Format
	{
		get
		{
			return m_Format;
		}
		set
		{
			m_Format = value;
		}
	}

	public override string DefaultTemplateName
	{
		get
		{
			if (Format == SPMobileListViewIteratorFormat.List)
			{
				return "MobileListViewIterator";
			}
			return base.DefaultTemplateName;
		}
	}

	private NodeViewSettings PerLocView
	{
		get
		{
			if (m_View == null)
			{
				MetadataNavigationSettings metadataNavigationSettings = MetadataNavigationSettings.GetMetadataNavigationSettings(List);
				Guid empty = Guid.Empty;
				SPFolder folder = Web.GetFolder(SPContext.Current.RootFolderUrl);
				empty = folder.UniqueId;
				MetadataNavigationSettings metadataNavigationSettings2 = MetadataNavigationSettings.GetMetadataNavigationSettings(Web, ListId);
				MetadataNavigationHierarchy metadataNavigationHierarchy = metadataNavigationSettings2.ConfiguredHierarchies[0];
				m_View = metadataNavigationSettings.LookupNodeSettingsRecursiveSlow(List, metadataNavigationHierarchy.FieldId, empty.ToString());
			}
			return m_View;
		}
	}

	private SPView FirstValidMobileView
	{
		get
		{
			if (m_firstValidMobileView == null)
			{
				if (IsPLVSupported())
				{
					foreach (ConfiguredView item in PerLocView)
					{
						if (item.Index != 0)
						{
							continue;
						}
						foreach (SPView view in List.Views)
						{
							if (item.ViewId == view.ID)
							{
								m_firstValidMobileView = view;
							}
						}
					}
				}
				else
				{
					m_firstValidMobileView = SPMobileUtility.GetMobileViewFromList(List, SharePointContext);
				}
			}
			return m_firstValidMobileView;
		}
	}

	public SelectionList ListViewSelectionListControl
	{
		get
		{
			if (m_ListViewSelectionListControl == null)
			{
				m_ListViewSelectionListControl = new SelectionList
				{
					BreakAfter = BreakAfter
				};
			}
			return m_ListViewSelectionListControl;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		Controls.Clear();
		if (Format == SPMobileListViewIteratorFormat.DropDown)
		{
			CreateChildControlsAsDropDown();
		}
	}

	private bool IsPLVSupported()
	{
		if (PerLocView != null)
		{
			return PerLocView.Count == List.Views.Count;
		}
		return false;
	}

	private List<SPView> GetUnmatchMobileViews(SPView targetView)
	{
		if (targetView == null)
		{
			throw new ArgumentNullException("targetView");
		}
		string serverRelativeUrl = targetView.ServerRelativeUrl;
		List<SPView> list = new List<SPView>();
		if (IsPLVSupported())
		{
			foreach (ConfiguredView item in PerLocView)
			{
				if (item.Index <= 0)
				{
					continue;
				}
				foreach (SPView view in List.Views)
				{
					if (item.ViewId == view.ID)
					{
						list.Add(view);
					}
				}
			}
		}
		else
		{
			foreach (SPView view2 in List.Views)
			{
				if (!SPMobileUtility.IsViewExcluded(view2, SharePointContext) && !serverRelativeUrl.Equals(view2.ServerRelativeUrl))
				{
					list.Add(view2);
				}
			}
		}
		list.Sort(new ViewNameComparer());
		return list;
	}

	internal MobileListItem ConvertToListItem(SPView view)
	{
		MobileListItem mobileListItem = new MobileListItem();
		if (view != null)
		{
			mobileListItem.Text = GetEllipsisString(view.Title);
			mobileListItem.Value = Convert.ToString(view.ID, CultureInfo.InvariantCulture);
			if (ViewId != Guid.Empty)
			{
				mobileListItem.Selected = view.ID == ViewId;
			}
			else
			{
				mobileListItem.Selected = view.ID == FirstValidMobileView.ID;
			}
		}
		return mobileListItem;
	}

	private void CreateChildControlsAsDropDown()
	{
		if (FirstValidMobileView == null || View == null)
		{
			return;
		}
		List<SPView> unmatchMobileViews = GetUnmatchMobileViews(FirstValidMobileView);
		if (unmatchMobileViews.Count == 0 || SubControlNumberLimit == 1)
		{
			CreateCurrentViewLabel(FirstValidMobileView);
			return;
		}
		int num = 1;
		foreach (SPView item3 in unmatchMobileViews)
		{
			if (!NeedEllipsisRendering || checked(num++) < SubControlNumberLimit)
			{
				MobileListItem item = ConvertToListItem(item3);
				ListViewSelectionListControl.Items.Add(item);
				continue;
			}
			break;
		}
		MobileListItem item2 = ConvertToListItem(FirstValidMobileView);
		ListViewSelectionListControl.Items.Insert(0, item2);
		Controls.Add(ListViewSelectionListControl);
	}

	private void CreateCurrentViewLabel(SPView view)
	{
		if (view == null)
		{
			throw new ArgumentNullException("view");
		}
		CultureInfo invariantCulture = CultureInfo.InvariantCulture;
		string format = SPResource.GetString("MobileViewSelectorLabel");
		SPMobileLabel sPMobileLabel = new SPMobileLabel();
		sPMobileLabel.Text = string.Format(invariantCulture, format, new object[1] { view.Title });
		SPMobileLabel child = sPMobileLabel;
		Controls.Add(child);
	}

	public MobileListViewIterator()
	{
	}
}
