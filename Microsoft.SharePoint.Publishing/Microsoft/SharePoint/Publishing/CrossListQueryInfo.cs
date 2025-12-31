using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Contains data about how to perform a query using an SPCrossListQuery object with audience targeting.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CrossListQueryInfo
{
	private string query;

	private string lists;

	private uint rowLimit = uint.MaxValue;

	private string viewFields;

	private string webs;

	private bool filterByAudience;

	private bool groupByAudience;

	private string audienceFieldId;

	private bool groupByAscending;

	private bool showUntargetedItems;

	private string webUrl;

	private bool useCache = true;

	private bool requestThrottleOverride;

	/// <summary>Sets the Collaborative Application Markup Language (CAML) Query attribute.</summary>
	public string Query
	{
		get
		{
			return query;
		}
		set
		{
			query = value;
		}
	}

	/// <summary>Sets the Collaborative Application Markup Language (CAML) Lists attribute.</summary>
	public string Lists
	{
		get
		{
			return lists;
		}
		set
		{
			lists = value;
		}
	}

	/// <summary>Sets the maximum number of rows allowed in this Content By Query Web Part.</summary>
	/// <returns>An integer representing the number of rows allowed in this Content By Query Web Part.</returns>
	public uint RowLimit
	{
		get
		{
			return rowLimit;
		}
		set
		{
			rowLimit = value;
		}
	}

	/// <summary>Sets the Collaborative Application Markup Language (CAML) ViewFields attribute.</summary>
	public string ViewFields
	{
		get
		{
			return viewFields;
		}
		set
		{
			viewFields = value;
		}
	}

	/// <summary>Sets the Collaborative Application Markup Language (CAML) Webs attribute.</summary>
	public string Webs
	{
		get
		{
			return webs;
		}
		set
		{
			webs = value;
		}
	}

	/// <summary>Specifies whether to filter data by audience.</summary>
	public bool FilterByAudience
	{
		get
		{
			return filterByAudience;
		}
		set
		{
			filterByAudience = value;
		}
	}

	/// <summary>Specify whether the Collaborative Application Markup Language (CAML) is grouped by audience.</summary>
	public bool GroupByAudience
	{
		get
		{
			return groupByAudience;
		}
		set
		{
			groupByAudience = value;
		}
	}

	public string AudienceFieldId
	{
		get
		{
			if (!string.IsNullOrEmpty(audienceFieldId))
			{
				return audienceFieldId;
			}
			return CrossListQueryCacheConstants.AudienceFieldColumnId;
		}
		set
		{
			audienceFieldId = value;
		}
	}

	/// <summary>Specifies whether the Collaborative Application Markup Language (CAML) is grouped in ascending order.</summary>
	public bool GroupByAscending
	{
		get
		{
			return groupByAscending;
		}
		set
		{
			groupByAscending = value;
		}
	}

	/// <summary>Specifies whether to show items that are not targeted.</summary>
	public bool ShowUntargetedItems
	{
		get
		{
			return showUntargetedItems;
		}
		set
		{
			showUntargetedItems = value;
		}
	}

	/// <summary>Gets or sets the Web URL to run the Collaborative Application Markup Language (CAML) query on.</summary>
	public string WebUrl
	{
		get
		{
			return webUrl;
		}
		set
		{
			webUrl = value;
		}
	}

	/// <summary>Gets or sets a value that indicates whether or not cache should be used.</summary>
	public bool UseCache
	{
		get
		{
			return useCache;
		}
		set
		{
			useCache = value;
		}
	}

	internal bool RequestThrottleOverride
	{
		get
		{
			return requestThrottleOverride;
		}
		set
		{
			requestThrottleOverride = value;
		}
	}

	/// <summary>Creates a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.CrossListQueryInfo" /> object.</summary>
	public CrossListQueryInfo()
	{
	}
}
