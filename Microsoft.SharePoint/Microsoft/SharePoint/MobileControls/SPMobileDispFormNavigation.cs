using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a link to a form that displays a particular item from a list. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileDispFormNavigation : SPMobileLinkNavigation
{
	private int m_currentItemIndex = -1;

	private SPListItemCollection m_listItems;

	/// <summary>Gets a value indicating whether the hyperlink is visible.</summary>
	/// <returns>true if the hyperlink is visible; otherwise, false.</returns>
	protected override bool DisplayNavigation => AllowView(ListItem);

	/// <summary>Gets the URL of the content type of the current list item.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the content type of the current list item.</returns>
	protected override string ContentTypeUrl
	{
		get
		{
			if (ListItem == null || ListItem.ContentType == null)
			{
				return base.ContentTypeUrl;
			}
			return ListItem.ContentType.MobileDisplayFormUrl;
		}
	}

	protected int CurrentItemIndex
	{
		get
		{
			if (-1 == m_currentItemIndex)
			{
				m_currentItemIndex = ListItems.GetItemIndexById(ItemId);
			}
			return m_currentItemIndex;
		}
	}

	internal SPListItemCollection ListItems
	{
		get
		{
			if (m_listItems == null && List != null)
			{
				SPQuery sPQuery = new SPQuery();
				sPQuery.RowLimit = (uint)SPMobileUtility.GetRowLimit(Web);
				sPQuery.ViewFields = "<FieldRef Name=\"ID\"/>";
				SPQuery query = sPQuery;
				m_listItems = List.GetItems(query);
			}
			return m_listItems;
		}
	}

	/// <summary>Gets the URL of the form that displays the list item.</summary>
	/// <returns>A <see cref="T:System.String" /> representing the URL of the form that displays the list item.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override string GenerateUrl()
	{
		string dispFormUrl = SPMobileUtility.GetDispFormUrl(View, Item, SharePointContext);
		return SPMobileUtility.TryAppendFilterQueryStringsFromCurrentUrl(dispFormUrl);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileDispFormNavigation" /> class. </summary>
	public SPMobileDispFormNavigation()
	{
	}
}
