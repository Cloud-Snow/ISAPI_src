using System;
using System.Web;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.SharePoint.Publishing;

public sealed class SearchTokenExpansionContext
{
	public const string TokenExpansionListIdName = "ListId";

	public const string TokenExpansionListItemIdName = "ListItemId";

	public const string TokenExpansionTermIdName = "TermId";

	public const string TokenExpansionTermSetIdName = "TermSetId";

	public const string TokenExpansionTermStoreIdName = "TermStoreId";

	private readonly Guid listId = Guid.Empty;

	private readonly int listItemId;

	private string url;

	private readonly Guid termId;

	private readonly Guid termSetId;

	private readonly Guid termStoreId;

	private SPList list;

	private SPListItem listItem;

	private Term term;

	private SPTimeZone timeZone;

	public string Url
	{
		get
		{
			return url;
		}
		private set
		{
			url = value;
		}
	}

	public SPList List
	{
		get
		{
			if (list == null && listId != Guid.Empty && SPContext.Current != null && SPContext.Current.Web != null && SPContext.Current.Web.Lists != null)
			{
				list = SPContext.Current.Web.Lists[listId];
			}
			return list;
		}
		private set
		{
			list = value;
		}
	}

	public SPListItem ListItem
	{
		get
		{
			if (listItem == null)
			{
				if (SPContext.Current != null && SPContext.Current.ListItem != null)
				{
					listItem = SPContext.Current.ListItem;
				}
				else if (listItemId > 0 && List != null)
				{
					listItem = List.GetItemById(listItemId);
				}
			}
			return listItem;
		}
		private set
		{
			listItem = value;
		}
	}

	public Term Term
	{
		get
		{
			if (term == null && termId != Guid.Empty && termSetId != Guid.Empty && termStoreId != Guid.Empty && TaxonomyNavigationContext.Current != null)
			{
				term = TaxonomyNavigationContext.Current.GetReaderElevatedNavigationTermIfAuthorized(termStoreId, termSetId, termId);
				if (term == null)
				{
					term = TaxonomyContext.GetTerm(termStoreId, termSetId, termId);
				}
			}
			return term;
		}
		private set
		{
			term = value;
		}
	}

	public static SearchTokenExpansionContext Current
	{
		get
		{
			SearchTokenExpansionContext searchTokenExpansionContext = new SearchTokenExpansionContext();
			if (SPContext.Current != null)
			{
				searchTokenExpansionContext.List = SPContext.Current.List;
			}
			if (SPContext.Current != null && SPContext.Current.List != null)
			{
				searchTokenExpansionContext.ListItem = SPContext.Current.ListItem;
			}
			if (HttpContext.Current != null && HttpContext.Current.Request != null)
			{
				searchTokenExpansionContext.Url = HttpContext.Current.Request.RawUrl;
			}
			if (TaxonomyNavigationContext.Current != null)
			{
				searchTokenExpansionContext.Term = TaxonomyNavigationContext.Current.GetReaderElevatedNavigationTermIfAuthorized();
			}
			return searchTokenExpansionContext;
		}
	}

	internal SPTimeZone TimeZone
	{
		get
		{
			return timeZone;
		}
		private set
		{
			timeZone = value;
		}
	}

	private SearchTokenExpansionContext()
	{
	}

	public SearchTokenExpansionContext(Guid listId, int listItemId, string url, Guid termId, Guid termSetId, Guid termStoreId, int timeZoneId = -1)
	{
		this.listId = listId;
		this.listItemId = listItemId;
		this.url = url;
		this.termId = termId;
		this.termSetId = termSetId;
		this.termStoreId = termStoreId;
		timeZone = TimeZoneManager.LookupTimeZone(timeZoneId);
	}

	public static SearchTokenExpansionContext GetContextFromQueryProperties(QueryProperties properties)
	{
		Guid result = Guid.Empty;
		int result2 = 0;
		Guid result3 = Guid.Empty;
		Guid result4 = Guid.Empty;
		Guid result5 = Guid.Empty;
		if (!properties.ContainsKey("ListId") && !properties.ContainsKey("ListItemId") && !properties.ContainsKey("TermId") && !properties.ContainsKey("TermSetId") && !properties.ContainsKey("TermStoreId"))
		{
			return Current;
		}
		if (properties.ContainsKey("ListId") && properties["ListId"] != null && !Guid.TryParse(properties["ListId"].ToString(), out result))
		{
			result = Guid.Empty;
		}
		if (properties.ContainsKey("ListItemId") && properties["ListItemId"] != null && !int.TryParse(properties["ListItemId"].ToString(), out result2))
		{
			result2 = 0;
		}
		if (properties.ContainsKey("TermId") && properties["TermId"] != null && !Guid.TryParse(properties["TermId"].ToString(), out result3))
		{
			result3 = Guid.Empty;
		}
		if (properties.ContainsKey("TermSetId") && properties["TermSetId"] != null && !Guid.TryParse(properties["TermSetId"].ToString(), out result4))
		{
			result4 = Guid.Empty;
		}
		if (properties.ContainsKey("TermStoreId") && properties["TermStoreId"] != null && !Guid.TryParse(properties["TermStoreId"].ToString(), out result5))
		{
			result5 = Guid.Empty;
		}
		return new SearchTokenExpansionContext(result, result2, properties.ResultsUrl, result3, result4, result5, properties.TimeZoneID);
	}
}
