using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Administration.Query;
using Microsoft.Office.Server.Search.Query.Gateway;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Represents a search query that uses the Keyword syntax.</summary>
[ClientCallableType(Name = "KeywordQuery", ServerTypeId = "{80173281-FFFD-47b6-9A49-312E06FF8428}", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class KeywordQuery : Query
{
	private SPTimeZone _TimeZone;

	private KeywordQueryPropertiesType_Client keywordQueryProperties_Client;

	/// <summary>Gets a list of the properties to return in the search results.</summary>
	/// <returns>The list of properties to return.</returns>
	public StringCollection SelectProperties => KeywordQueryProperties.SelectProperties;

	[ClientCallableProperty(Name = "SelectProperties", RequiredRight = ResourceRight.None)]
	public ClientStringCollection SelectProperties_Client => new ClientStringCollection(KeywordQueryProperties.SelectProperties);

	/// <summary>Gets the list of properties by which the search results are ordered. </summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Query.SortCollection" /> object.</returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public SortCollection SortList => KeywordQueryProperties.SortList;

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public bool EnableSorting
	{
		get
		{
			return KeywordQueryProperties.EnableSorting;
		}
		set
		{
			KeywordQueryProperties.EnableSorting = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public ReorderingRuleCollection ReorderingRules
	{
		get
		{
			return KeywordQueryProperties.ReorderingRules;
		}
		set
		{
			KeywordQueryProperties.ReorderingRules = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public string HiddenConstraints
	{
		get
		{
			return KeywordQueryProperties.HiddenConstraints;
		}
		set
		{
			KeywordQueryProperties.HiddenConstraints = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether "URL smashing" (creating a URL by combining the query terms) is enabled.</summary>
	/// <returns>true if URL smashing is enabled; otherwise, false.</returns>
	public bool EnableUrlSmashing
	{
		get
		{
			return KeywordQueryProperties.EnableUrlSmashing;
		}
		set
		{
			KeywordQueryProperties.EnableUrlSmashing = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.TimeZoneInfo" />
	/// .
	/// </returns>
	public SPTimeZone TimeZone
	{
		get
		{
			return _TimeZone;
		}
		set
		{
			_TimeZone = value;
			KeywordQueryProperties.TimeZoneID = ((int?)value?.ID) ?? (-1);
		}
	}

	[ClientCallableProperty(Name = "TimeZoneId", RequiredRight = ResourceRight.None)]
	public int TimeZoneId
	{
		get
		{
			if (_TimeZone == null)
			{
				return -1;
			}
			return _TimeZone.ID;
		}
		set
		{
			TimeZone = Microsoft.Office.Server.Search.Query.TimeZoneManager.LookupTimeZone(value);
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Collections.Generic.List`1" />
	/// .
	/// </returns>
	public StringCollection RefinementFilters
	{
		get
		{
			return KeywordQueryProperties.RefinementFilters;
		}
		set
		{
			KeywordQueryProperties.RefinementFilters = value;
		}
	}

	[ClientCallableProperty(Name = "RefinementFilters", RequiredRight = ResourceRight.None)]
	public ClientStringCollection RefinementFilters_Client
	{
		get
		{
			return new ClientStringCollection(KeywordQueryProperties.RefinementFilters);
		}
		set
		{
			KeywordQueryProperties.RefinementFilters = value.ToStringCollection();
		}
	}

	public string TrimDuplicatesOnProperty
	{
		get
		{
			return KeywordQueryProperties.TrimDuplicatesOnProperty;
		}
		set
		{
			KeywordQueryProperties.TrimDuplicatesOnProperty = value;
		}
	}

	public int TrimDuplicatesKeepCount
	{
		get
		{
			return KeywordQueryProperties.TrimDuplicatesKeepCount;
		}
		set
		{
			KeywordQueryProperties.TrimDuplicatesKeepCount = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public long TrimDuplicatesIncludeId
	{
		get
		{
			return KeywordQueryProperties.TrimDuplicatesIncludeId;
		}
		set
		{
			KeywordQueryProperties.TrimDuplicatesIncludeId = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Search.Query.SpellcheckMode" />
	/// .
	/// </returns>
	public SpellcheckMode EnableSpellcheck
	{
		get
		{
			return KeywordQueryProperties.EnableSpellcheck;
		}
		set
		{
			KeywordQueryProperties.EnableSpellcheck = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .
	/// </returns>
	public bool EnableFQL
	{
		get
		{
			return KeywordQueryProperties.EnableFQL;
		}
		set
		{
			KeywordQueryProperties.EnableFQL = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .
	/// </returns>
	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public string Refiners
	{
		get
		{
			return KeywordQueryProperties.Refiners;
		}
		set
		{
			KeywordQueryProperties.Refiners = value;
		}
	}

	public IDictionary<string, IList<RefinementInterval>> CustomRefinementIntervals
	{
		get
		{
			return KeywordQueryProperties.CustomRefinementIntervals;
		}
		set
		{
			KeywordQueryProperties.CustomRefinementIntervals = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Int32" />
	/// .
	/// </returns>
	public int MaxShallowRefinementHits
	{
		get
		{
			return KeywordQueryProperties.MaxShallowRefinementHits;
		}
		set
		{
			KeywordQueryProperties.MaxShallowRefinementHits = value;
		}
	}

	public int MaxSummaryLength
	{
		get
		{
			return KeywordQueryProperties.MaxSummaryLength;
		}
		set
		{
			KeywordQueryProperties.MaxSummaryLength = value;
		}
	}

	public int MaxUrlLength
	{
		get
		{
			return KeywordQueryProperties.MaxUrlLength;
		}
		set
		{
			KeywordQueryProperties.MaxUrlLength = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Search.Query.ResubmitFlag" />
	/// .
	/// </returns>
	public ResubmitFlag ResubmitFlags
	{
		get
		{
			return KeywordQueryProperties.ResubmitFlags;
		}
		set
		{
			KeywordQueryProperties.ResubmitFlags = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .
	/// </returns>
	public string SimilarTo
	{
		get
		{
			return KeywordQueryProperties.SimilarTo;
		}
		set
		{
			KeywordQueryProperties.SimilarTo = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .
	/// </returns>
	public SimilarType SimilarType
	{
		get
		{
			return KeywordQueryProperties.SimilarType;
		}
		set
		{
			KeywordQueryProperties.SimilarType = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .
	/// </returns>
	public bool SortSimilar
	{
		get
		{
			return KeywordQueryProperties.SortSimilar;
		}
		set
		{
			KeywordQueryProperties.SortSimilar = value;
		}
	}

	public string UserContextGroupID
	{
		get
		{
			return KeywordQueryProperties.UserContextGroupID;
		}
		set
		{
			KeywordQueryProperties.UserContextGroupID = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .
	/// </returns>
	public string UserContextData
	{
		get
		{
			return KeywordQueryProperties.UserContextData;
		}
		set
		{
			KeywordQueryProperties.UserContextData = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public string CollapseSpecification
	{
		get
		{
			return KeywordQueryProperties.CollapseSpecification;
		}
		set
		{
			KeywordQueryProperties.CollapseSpecification = value;
		}
	}

	public long GenerationId
	{
		get
		{
			return KeywordQueryProperties.GenerationId;
		}
		set
		{
			KeywordQueryProperties.GenerationId = value;
		}
	}

	public bool IsCachable
	{
		get
		{
			return KeywordQueryProperties.IsCachable;
		}
		set
		{
			KeywordQueryProperties.IsCachable = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .
	/// </returns>
	public string SearchTerms => base.QueryProxy.GetSearchTerms(KeywordQueryProperties);

	internal KeywordQueryProperties KeywordQueryProperties => base.QueryProperties as KeywordQueryProperties;

	[ClientCallableProperty(Name = "Properties", RequiredRight = ResourceRight.None)]
	public KeywordQueryPropertiesType_Client KeywordQueryProperties_Client
	{
		get
		{
			if (keywordQueryProperties_Client == null)
			{
				keywordQueryProperties_Client = new KeywordQueryPropertiesType_Client(KeywordQueryProperties);
			}
			return keywordQueryProperties_Client;
		}
	}

	/// <param name="site"></param>
	public KeywordQuery(SPSite site)
		: base(site)
	{
	}

	public KeywordQuery(SPWeb web)
		: base(web)
	{
	}

	[ClientCallableMethod(RequiredRight = ResourceRight.None)]
	public KeywordQuery()
		: base((SPWeb)null)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.KeywordQuery" /> class, based on the specified application name.</summary>
	/// <param name="Application"></param>
	[Obsolete]
	public KeywordQuery(string Application)
		: base(Application)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.KeywordQuery" /> class, based on the specified Shared Services Provider context.</summary>
	/// <param name="context"></param>
	public KeywordQuery(ServerContext context)
		: base(context)
	{
	}

	/// <param name="Proxy"></param>
	public KeywordQuery(SearchServiceApplicationProxy Proxy)
		: base(Proxy)
	{
	}

	internal KeywordQuery(SearchServiceApplication Application)
		: base(Application)
	{
	}

	internal override void SerializeQuery(XmlTextWriter xmlWriter)
	{
		base.SerializeQuery(xmlWriter);
		xmlWriter.WriteAttributeString("KeywordType", bool.TrueString);
		xmlWriter.WriteAttributeString("HiddenConstraints", KeywordQueryProperties.HiddenConstraints);
		xmlWriter.WriteEndElement();
	}

	internal override void DeserializeQuery(XmlTextReader xmlReader)
	{
		base.DeserializeQuery(xmlReader);
		KeywordQueryProperties.HiddenConstraints = xmlReader.GetAttribute("HiddenConstraints");
		if (string.IsNullOrEmpty(KeywordQueryProperties.HiddenConstraints))
		{
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "HiddenConstraints");
		}
	}

	internal override void SetQueryAuditData()
	{
		AuditEvent(KeywordQueryProperties.HiddenConstraints);
	}

	internal override QueryProperties CreateQueryProperties()
	{
		return new KeywordQueryProperties();
	}

	internal override ISearchQueryServiceApplication CreateQueryProxy(string Application)
	{
		return new KeywordQueryInternal(Application);
	}

	internal override void PreQueryExecute()
	{
		base.PreQueryExecute();
		if (SelectProperties.Count == 0)
		{
			KeywordQueryProperties keywordQueryProperties = (KeywordQueryProperties)base.QueryProperties;
			keywordQueryProperties.SelectProperties = Microsoft.Office.Server.Search.Query.Configuration.Properties;
			if (object.Equals(keywordQueryProperties.SourceId, Source.LocalPeopleSourceId))
			{
				keywordQueryProperties.SelectProperties = Microsoft.Office.Server.Search.Query.Configuration.PeopleProperties;
			}
		}
	}
}
