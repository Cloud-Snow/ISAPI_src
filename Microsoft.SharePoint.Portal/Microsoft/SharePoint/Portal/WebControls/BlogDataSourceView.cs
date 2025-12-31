using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class BlogDataSourceView : SPDataSourceView
{
	private IDataSource m_Owner;

	private BlogView m_OwnerControl;

	private bool m_IsPublic;

	public BlogDataSourceView(IDataSource owner, BlogView ownerControl, bool isPublic)
		: base(owner, string.Empty)
	{
		m_Owner = owner;
		m_OwnerControl = ownerControl;
		m_IsPublic = isPublic;
	}

	protected override IEnumerable ExecuteSelect(DataSourceSelectArguments arguments)
	{
		Guid id = Guid.Empty;
		IOrderedDictionary values = base.SelectParameters.GetValues(HttpContext.Current, (Control)m_Owner);
		foreach (DictionaryEntry item in values)
		{
			string text = ((string)item.Key).ToUpperInvariant();
			if (text == "SITEID")
			{
				id = new Guid((string)item.Value);
			}
		}
		SPList sPList = null;
		IEnumerable enumerable = null;
		using SPSite sPSite = new SPSite(id);
		string text2 = sPSite.RootWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:BlogWebId"];
		if (string.IsNullOrEmpty(text2))
		{
			return new SPDataSourceViewResultItem[0];
		}
		new Guid(text2);
		sPList = BlogViewUtility.GetList(m_OwnerControl.BlogWeb, SPListTemplateType.Posts);
		string formattedQuery = "";
		string formattedViewFields = "";
		string formattedList = "";
		string formattedWeb = "";
		uint nRowLimit = 0u;
		string[] fieldList = null;
		SortedList<string, object> queryParameters = new SortedList<string, object>();
		GetQueryAndFieldStringFromSelectCommand(out formattedQuery, out formattedViewFields, out formattedList, out formattedWeb, out fieldList, out nRowLimit, queryParameters, arguments);
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = formattedQuery;
		sPQuery.ViewAttributes = "ModerationType=\"HideUnapproved\"";
		sPQuery.DatesInUtc = true;
		if (!string.IsNullOrEmpty(formattedViewFields))
		{
			sPQuery.ViewFields = formattedViewFields;
		}
		if (base.Scope != SPViewScope.Default)
		{
			sPQuery.ViewAttributes = "Scope=" + base.Scope;
		}
		if (!string.IsNullOrEmpty(formattedViewFields))
		{
			sPQuery.ViewFields = formattedViewFields;
		}
		if (nRowLimit != 0)
		{
			sPQuery.RowLimit = nRowLimit;
		}
		SPListItemCollection items = sPList.GetItems(sPQuery);
		if (items.Count == 0 && m_IsPublic)
		{
			m_OwnerControl.Hidden = true;
		}
		return ConvertToIEnumerableWrappers(items, arguments.StartRowIndex, arguments.MaximumRows, fieldList);
	}

	private IEnumerable ConvertToIEnumerableWrappers(SPListItemCollection items, int firstRow, int rowCount, string[] fieldList)
	{
		int count = items.Count;
		if (firstRow < 0)
		{
			firstRow = 0;
		}
		if (rowCount <= 0)
		{
			rowCount = count;
		}
		checked
		{
			int num = firstRow + rowCount - 1;
			if (num >= count)
			{
				num = count - 1;
				rowCount = num - firstRow + 1;
			}
			SPDataSourceViewResultItem[] array = new SPDataSourceViewResultItem[rowCount];
			int num2 = 0;
			for (int i = firstRow; i <= num; i++)
			{
				array[num2++] = new SPDataSourceViewResultItem(this, items[i], fieldList, base.UseInternalName, base.IncludeHidden);
			}
			return array;
		}
	}
}
