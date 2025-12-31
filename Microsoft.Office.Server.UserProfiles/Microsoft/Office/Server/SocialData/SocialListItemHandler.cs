using System;
using System.Web.UI;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.SocialData;

internal class SocialListItemHandler
{
	public static string ListIdKeyName = "listid";

	public static string ItemIdKeyName = "id";

	private SPList m_list;

	private bool m_listInitialized;

	private SPListItem m_item;

	private bool m_itemInitalized;

	private string ListId { get; set; }

	private string ItemId { get; set; }

	private SPList List
	{
		get
		{
			if (!m_listInitialized)
			{
				m_listInitialized = true;
				Guid guid = Guid.Empty;
				try
				{
					guid = new Guid(ListId);
				}
				catch (ArgumentNullException)
				{
				}
				catch (FormatException)
				{
				}
				catch (OverflowException)
				{
				}
				if (Guid.Empty.Equals(guid))
				{
					return null;
				}
				m_list = SPContext.Current.Web.Lists[guid];
				return m_list;
			}
			return m_list;
		}
	}

	private SPListItem Item
	{
		get
		{
			if (!m_itemInitalized && List != null)
			{
				m_itemInitalized = true;
				int result = 0;
				if (int.TryParse(ItemId, out result))
				{
					m_item = List.GetItemById(result);
				}
				else if (!List.HasExternalDataSource && List.Fields.ContainsField("RecurrenceID"))
				{
					m_item = QueryItemById("RecurrenceID", "DateTime", ItemId);
				}
				else if (List.HasExternalDataSource)
				{
					m_item = QueryItemById("BdcIdentity", "Text", ItemId);
				}
			}
			return m_item;
		}
	}

	public bool IsItemAvailable => Item != null;

	public string ListTitle
	{
		get
		{
			string result = string.Empty;
			if (List != null)
			{
				result = List.Title;
			}
			return result;
		}
	}

	public string ItemName
	{
		get
		{
			string result = string.Empty;
			if (IsItemAvailable)
			{
				result = ((!List.HasExternalDataSource) ? Item.Name : (string.IsNullOrEmpty(Item.Title) ? List.DataSource.GetProperty("Entity") : Item.Title));
			}
			return result;
		}
	}

	public Uri ItemUrl
	{
		get
		{
			if (!IsItemAvailable)
			{
				return null;
			}
			string empty = string.Empty;
			empty = ((List.BaseType != SPBaseType.DocumentLibrary) ? (SPContext.Current.Web.Url.TrimEnd('/') + "/" + List.Forms[PAGETYPE.PAGE_DISPLAYFORM].Url.TrimStart('/') + "?ID=" + ItemId) : (SPContext.Current.Web.Url.TrimEnd('/') + "/" + Item.Url.TrimStart('/')));
			return new Uri(empty);
		}
	}

	private SPListItem QueryItemById(string fieldName, string fieldType, string id)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.RowLimit = 1u;
		sPQuery.ExpandRecurrence = true;
		sPQuery.Query = "<Query><Where><Eq><FieldRef Name='" + fieldName + "' /><Value Type='" + fieldType + "'>" + id + "</Value></Eq></Where></Query>";
		SPListItem result = null;
		SPListItemCollection items = List.GetItems(sPQuery);
		if (items != null && items.Count == 1)
		{
			result = items[0];
		}
		return result;
	}

	public SocialListItemHandler(Page page)
	{
		ListId = SPRequestParameterUtility.GetValue<string>(page.Request, ListIdKeyName);
		ItemId = SPRequestParameterUtility.GetValue<string>(page.Request, ItemIdKeyName);
	}

	public SocialListItemHandler(string listId, string itemId)
	{
		ListId = listId;
		ItemId = itemId;
	}
}
