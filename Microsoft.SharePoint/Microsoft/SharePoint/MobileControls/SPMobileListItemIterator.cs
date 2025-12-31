using System;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a list of items that are returned by a query.   </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileListItemIterator : SPMobileComponent
{
	private string m_QueryString = string.Empty;

	/// <summary>Gets the name of the default template that is used to render the list. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the list's default template.</returns>
	public override string DefaultTemplateName => SPMobileUtility.GetViewMode() switch
	{
		SPMobilePageViewMode.Simple => "MobileSimpleViewListItemIterator", 
		SPMobilePageViewMode.Detail => "MobileListItemIterator", 
		SPMobilePageViewMode.Thumbnail => "MobileThumbnailViewListItemIterator", 
		_ => base.DefaultTemplateName, 
	};

	/// <summary>Gets or sets the name of the template for the symbols that visually separate the items from each other when rendered.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the template that defines the separator characters.</returns>
	public virtual string ListItemSeparatorTemplateName { get; set; }

	/// <summary>Gets a value that represents the maximum number of items that can be rendered.</summary>
	/// <returns>An <see cref="T:System.Int32" /> that represents the maximum number of items that can be rendered on the current mobile form or page.</returns>
	protected int RowLimit => SPMobileUtility.GetRowLimit(Web);

	/// <summary>Gets or sets the query that will determine which list items are rendered.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the Collaborative Application Markup Language (CAML) query. </returns>
	public virtual string QueryString
	{
		get
		{
			if (string.IsNullOrEmpty(m_QueryString) && View != null)
			{
				return View.Query;
			}
			return m_QueryString;
		}
		set
		{
			m_QueryString = value;
		}
	}

	internal virtual SPQuery ListItemQuery
	{
		get
		{
			SPQuery sPQuery = new SPQuery(View);
			sPQuery.RowLimit = (uint)RowLimit;
			if (List.RootFolderUrl != MobileContext.CurrentFolderUrl)
			{
				sPQuery.Folder = MobileContext.CurrentFolder;
			}
			string filterFieldQueryString = SPMobileUtility.GetFilterFieldQueryString();
			string text = SPMobileUtility.GetFilterValueQueryString();
			if (!string.IsNullOrEmpty(filterFieldQueryString) && !string.IsNullOrEmpty(text))
			{
				SPField fieldByInternalName = List.Fields.GetFieldByInternalName(filterFieldQueryString, bThrowException: false);
				if (fieldByInternalName is SPFieldBoolean)
				{
					if (SPUtility.StsCompareStrings(text, SPResource.GetString("Yes")))
					{
						text = "1";
					}
					else if (SPUtility.StsCompareStrings(text, SPResource.GetString("No")))
					{
						text = "0";
					}
				}
				string query = sPQuery.Query;
				string text2 = ((fieldByInternalName is SPFieldMultiLineText) ? "Note" : "Text");
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.Append("<Contains>");
				stringBuilder.Append("<FieldRef Name='" + SPHttpUtility.HtmlEncode(filterFieldQueryString) + "'/>");
				stringBuilder.Append("<Value Type='" + text2 + "'>" + SPHttpUtility.HtmlEncode(text) + "</Value>");
				stringBuilder.Append("</Contains>");
				string text3 = "<Where>";
				string text4 = "</Where>";
				if (query.IndexOf(text3, StringComparison.Ordinal) == -1)
				{
					query = text3 + stringBuilder.ToString() + text4 + query;
				}
				else
				{
					string text5 = query.Replace(text3, "<Where><And>" + stringBuilder.ToString());
					query = text5.Replace(text4, "</And></Where>");
				}
				sPQuery.Query = query;
			}
			return sPQuery;
		}
	}

	internal void InstantiateItemSeparator()
	{
		SPMobileUtility.InstantiateSeparatorTemplate(ListItemSeparatorTemplateName, Controls, weightless: true);
	}

	/// <summary>Creates controls for each field to be rendered on the mobile list view page. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		Controls.Clear();
		bool flag = false;
		foreach (SPListItem item in QueryListItems())
		{
			if (AllowView(item))
			{
				if (flag)
				{
					InstantiateItemSeparator();
				}
				else
				{
					flag = true;
				}
				TemplateName = DefaultTemplateName;
				SPMobileTemplateContainer sPMobileTemplateContainer = new SPMobileTemplateContainer();
				sPMobileTemplateContainer.Item = item;
				Template.InstantiateIn(sPMobileTemplateContainer);
				Controls.Add(sPMobileTemplateContainer);
			}
		}
		if (!flag)
		{
			string filterFieldQueryString = SPMobileUtility.GetFilterFieldQueryString();
			if (!string.IsNullOrEmpty(filterFieldQueryString))
			{
				Controls.Add(new Label
				{
					Text = SPResource.GetString("MobileNoItemWithFilterText")
				});
			}
		}
	}

	/// <summary>Gets the collection of list items returned by the query in <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileListItemIterator.QueryString" />. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPListItemCollection" /> of list items that are returned by the query in <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileListItemIterator.QueryString" />.</returns>
	protected virtual SPListItemCollection QueryListItems()
	{
		return List.GetItems(ListItemQuery);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileListItemIterator" /> class. </summary>
	public SPMobileListItemIterator()
	{
	}
}
