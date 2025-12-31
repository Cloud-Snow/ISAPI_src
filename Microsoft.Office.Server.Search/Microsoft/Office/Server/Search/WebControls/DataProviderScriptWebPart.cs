using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ComVisible(false)]
[ScriptDescriptorComponentType("Srch.DataProvider")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:DataProviderScriptWebPart")]
public class DataProviderScriptWebPart : ScriptWebPart
{
	public delegate void QueryIssuingEventHandler(object sender, QueryIssuingEventArgs e);

	public class QueryIssuingEventArgs : EventArgs
	{
		private DataProviderScriptWebPart dataProvider;

		private ResultTableCollection result;

		public DataProviderScriptWebPart DataProvider => dataProvider;

		public ResultTableCollection Result
		{
			get
			{
				return result;
			}
			set
			{
				result = value;
			}
		}

		public QueryIssuingEventArgs(DataProviderScriptWebPart dataProvider)
		{
			this.dataProvider = dataProvider;
		}
	}

	internal const int DefaultResultsPerPage = 10;

	private bool isQueryStale;

	internal string searchSessionID;

	private ResultScriptWebPart parentResult;

	private string queryGroupName = QueryGroup.DefaultName;

	private string queryPropertiesTemplateUrl = "";

	private bool ignoreQueryPropertiesTemplateUrl;

	private string sourceId;

	private string sourceName;

	private string sourceLevel;

	private Microsoft.Office.Server.Search.WebControls.SourceIdentifier sourceIdentifier;

	private string collapseSpecification = string.Empty;

	private string queryTemplate = "{searchboxquery}";

	private List<ResultSort> fallbackSort;

	private List<RankRule> rankRules;

	private QueryState initialQueryState;

	private bool asynchronousResultRetrieval;

	private bool sendContentBeforeQuery = true;

	private bool batchClientQuery = true;

	private int fallbackLanguage = -1;

	private string fallbackRankingModelID = string.Empty;

	private bool enableStemming = true;

	private bool enablePhonetic;

	private bool enableNicknames;

	private bool enableInterleaving = true;

	private bool enableQueryRules = true;

	private bool enableOrderingHitHighlightedProperty;

	private int hitHighlightedMultivaluePropertyLimit = -1;

	private bool ignoreContextualScope;

	private bool scopeResultsToCurrentSite;

	private bool trimDuplicates = true;

	private Dictionary<string, object> propertyBag;

	private string clientType = string.Empty;

	private bool updateAjaxNavigate = true;

	private int summaryLength = 180;

	private int desiredSnippetLength = 90;

	private bool personalizedQuery;

	private List<RefinementCategory> fallbackRefinementFilters;

	private bool ignoreStaleServerQuery;

	private int timeZoneId = -1;

	internal bool IsQueryStale
	{
		get
		{
			return isQueryStale;
		}
		set
		{
			isQueryStale = value;
		}
	}

	internal string SearchSessionID
	{
		get
		{
			return searchSessionID;
		}
		set
		{
			searchSessionID = value;
		}
	}

	internal ResultScriptWebPart ParentResult
	{
		get
		{
			return parentResult;
		}
		set
		{
			parentResult = value;
		}
	}

	[ClientPropertyName("queryGroupName")]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public string QueryGroupName
	{
		get
		{
			if (ParentResult != null)
			{
				return ParentResult.QueryGroupName;
			}
			return queryGroupName;
		}
		set
		{
			queryGroupName = QueryGroup.NormalizeQueryGroupName(value);
		}
	}

	[ClientPropertyName("queryPropertiesTemplateUrl")]
	[DefaultValue("")]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public string QueryPropertiesTemplateUrl
	{
		get
		{
			if (ParentResult != null)
			{
				return ParentResult.GetQueryPropertiesTemplateUrl();
			}
			return queryPropertiesTemplateUrl;
		}
		set
		{
			queryPropertiesTemplateUrl = value;
		}
	}

	[ClientPropertyName("ignoreQueryPropertiesTemplateUrl")]
	[DefaultValue(false)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool IgnoreQueryPropertiesTemplateUrl
	{
		get
		{
			return ignoreQueryPropertiesTemplateUrl;
		}
		set
		{
			ignoreQueryPropertiesTemplateUrl = value;
		}
	}

	[ClientPropertyName("sourceID")]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public string SourceID
	{
		get
		{
			return SourceIdentifier.Id;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			if (Microsoft.Office.Server.Search.DataVerification.IsValidGuidString(value))
			{
				sourceIdentifier = null;
				sourceId = value;
			}
		}
	}

	[ClientPropertyName("sourceName")]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public string SourceName
	{
		get
		{
			return SourceIdentifier.Name;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			if (Microsoft.Office.Server.Search.DataVerification.IsValidString(value, Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeWhitespace, 0, out var _))
			{
				sourceIdentifier = null;
				sourceName = value;
			}
		}
	}

	[ClientPropertyName("sourceLevel")]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public string SourceLevel
	{
		get
		{
			return SourceIdentifier.Level;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			sourceIdentifier = null;
			sourceLevel = value;
		}
	}

	private Microsoft.Office.Server.Search.WebControls.SourceIdentifier SourceIdentifier
	{
		get
		{
			if (sourceIdentifier == null)
			{
				sourceIdentifier = Microsoft.Office.Server.Search.WebControls.SourceIdentifier.Create(sourceId, sourceName, sourceLevel);
			}
			return sourceIdentifier;
		}
	}

	[ClientPropertyName("collapseSpecification")]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public string CollapseSpecification
	{
		get
		{
			return collapseSpecification;
		}
		set
		{
			collapseSpecification = value;
		}
	}

	[ClientPropertyName("queryTemplate")]
	[DefaultValue("{searchboxquery}")]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public string QueryTemplate
	{
		get
		{
			return queryTemplate;
		}
		set
		{
			queryTemplate = value;
		}
	}

	[ClientPropertyName("fallbackSort")]
	[DefaultValue(null)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public List<ResultSort> FallbackSort
	{
		get
		{
			return fallbackSort;
		}
		set
		{
			fallbackSort = value;
		}
	}

	[DefaultValue(null)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public string FallbackSortJson
	{
		get
		{
			return base.ScriptSerializer.Serialize(FallbackSort);
		}
		set
		{
			FallbackSort = ScriptDeserialize<List<ResultSort>>(value);
		}
	}

	[ClientPropertyName("rankRules")]
	[DefaultValue(null)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public List<RankRule> RankRules
	{
		get
		{
			return rankRules;
		}
		set
		{
			rankRules = value;
		}
	}

	[DefaultValue(null)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public string RankRulesJson
	{
		get
		{
			return base.ScriptSerializer.Serialize(RankRules);
		}
		set
		{
			RankRules = base.ScriptSerializer.Deserialize<List<RankRule>>(value);
		}
	}

	[ClientPropertyName("initialQueryState")]
	[ExtenderControlProperty]
	public QueryState InitialQueryState
	{
		get
		{
			if (initialQueryState == null)
			{
				initialQueryState = new QueryState();
				Microsoft.Office.Server.Search.WebControls.KeywordQueryReader instance = Microsoft.Office.Server.Search.WebControls.KeywordQueryReader.GetInstance(Page);
				if (instance != null)
				{
					initialQueryState.k = instance.Keywords;
					if (initialQueryState.k == null)
					{
						initialQueryState.k = string.Empty;
					}
					initialQueryState.s = instance.StartAt;
					if (initialQueryState.s <= 1)
					{
						initialQueryState.s = 0;
					}
					initialQueryState.l = instance.QueryLanguageID;
					if (initialQueryState.l < 0)
					{
						initialQueryState.l = 0;
					}
					initialQueryState.m = instance.RankingModelID;
					if (initialQueryState.m == null)
					{
						initialQueryState.m = string.Empty;
					}
					initialQueryState.d = instance.TrimDuplicatesIncludeId;
					if (initialQueryState.d < 0)
					{
						initialQueryState.d = 0L;
					}
					initialQueryState.e = instance.ExpandSubstrate;
					if (initialQueryState.e < 0)
					{
						initialQueryState.e = -1;
					}
				}
			}
			return initialQueryState;
		}
	}

	[ClientPropertyName("initialResult")]
	[DefaultValue("")]
	[ExtenderControlProperty]
	public string InitialResult
	{
		get
		{
			if (!string.IsNullOrEmpty(InitialResultRef))
			{
				return string.Empty;
			}
			return GetInitialResult();
		}
	}

	[ClientPropertyName("initialResultRef")]
	[DefaultValue(null)]
	[ExtenderControlProperty]
	public string InitialResultRef { get; private set; }

	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool AsynchronousResultRetrieval
	{
		get
		{
			return asynchronousResultRetrieval;
		}
		set
		{
			asynchronousResultRetrieval = value;
		}
	}

	internal bool EffectiveAsynchronousResultRetrieval
	{
		get
		{
			bool flag = PublishingHttpModule.IsContextPageForOutputCache() && !Microsoft.Office.Server.Search.WebControls.SearchCommon.IsUserAnonymous;
			if (AsynchronousResultRetrieval || IsQueryStale || flag)
			{
				return !RenderOnServer;
			}
			return false;
		}
	}

	[DefaultValue(true)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool SendContentBeforeQuery
	{
		get
		{
			return sendContentBeforeQuery;
		}
		set
		{
			sendContentBeforeQuery = value;
		}
	}

	[ClientPropertyName("batched")]
	[DefaultValue(true)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool BatchClientQuery
	{
		get
		{
			return batchClientQuery;
		}
		set
		{
			batchClientQuery = value;
		}
	}

	[ClientPropertyName("active")]
	[DefaultValue(true)]
	[ExtenderControlProperty]
	public bool Active
	{
		get
		{
			if (base.AppManager != null && base.AppManager.QueryGroups.TryGetValue(QueryGroupName, out var value) && value != null)
			{
				return value.DataProvider == this;
			}
			return true;
		}
	}

	[ClientPropertyName("bypassResultTypes")]
	[DefaultValue(false)]
	[ExtenderControlProperty]
	public bool BypassResultTypes
	{
		get
		{
			if (base.AppManager != null && base.AppManager.QueryGroups.TryGetValue(QueryGroupName, out var value) && value != null && value.Displays != null && value.Displays.Count > 0)
			{
				return value.Displays.All((DisplayScriptWebPart cur) => !(cur is ResultScriptWebPart) || ((ResultScriptWebPart)cur).BypassResultTypes);
			}
			return false;
		}
	}

	[ClientPropertyName("processBestBets")]
	[DefaultValue(true)]
	[ExtenderControlProperty]
	public bool ProcessBestBets
	{
		get
		{
			if (base.AppManager != null && base.AppManager.QueryGroups.TryGetValue(QueryGroupName, out var value) && value != null && value.Displays != null && value.Displays.Count > 0)
			{
				return value.Displays.Any((DisplayScriptWebPart cur) => cur is ResultScriptWebPart && ((ResultScriptWebPart)cur).ShowBestBets);
			}
			return true;
		}
	}

	[ClientPropertyName("processPersonalFavorites")]
	[DefaultValue(true)]
	[ExtenderControlProperty]
	public bool ProcessPersonalFavorites
	{
		get
		{
			if (base.AppManager != null && base.AppManager.QueryGroups.TryGetValue(QueryGroupName, out var value) && value != null && value.Displays != null && value.Displays.Count > 0)
			{
				return value.Displays.Any((DisplayScriptWebPart cur) => cur is ResultScriptWebPart && ((ResultScriptWebPart)cur).ShowPersonalFavorites);
			}
			return true;
		}
	}

	[ClientPropertyName("resultsPerPage")]
	[DefaultValue(10)]
	[ExtenderControlProperty]
	public int ResultsPerPage
	{
		get
		{
			if (base.AppManager != null && base.AppManager.QueryGroups.TryGetValue(QueryGroupName, out var value) && value != null && value.Displays != null && value.Displays.Count > 0)
			{
				return value.Displays.Max((DisplayScriptWebPart cur) => (cur is ResultScriptWebPart) ? ((ResultScriptWebPart)cur).NumberOfResultsToRequest : 0);
			}
			return 10;
		}
	}

	[ClientPropertyName("selectedRefiners")]
	[DefaultValue(null)]
	[ExtenderControlProperty]
	public string[] SelectedRefiners
	{
		get
		{
			if (base.AppManager != null && base.AppManager.QueryGroups.TryGetValue(QueryGroupName, out var value) && value != null && value.Displays != null && value.Displays.Count > 0)
			{
				IEnumerable<string[]> all = from d in value.Displays
					where d != null && d is Microsoft.Office.Server.Search.WebControls.IRefinerProvider
					select ((Microsoft.Office.Server.Search.WebControls.IRefinerProvider)d).SelectedRefiners;
				return ScriptWebPart.Union(all, StringComparer.Ordinal).ToArray();
			}
			return null;
		}
	}

	[ClientPropertyName("selectedProperties")]
	[DefaultValue(null)]
	[ExtenderControlProperty]
	public string[] SelectedProperties
	{
		get
		{
			if (base.AppManager != null && base.AppManager.QueryGroups.TryGetValue(QueryGroupName, out var value) && value != null && value.Displays != null && value.Displays.Count > 0)
			{
				IEnumerable<string[]> all = from d in value.Displays
					where d != null && d is ResultScriptWebPart
					select (d as ResultScriptWebPart).SelectedProperties;
				return ScriptWebPart.Union(all, StringComparer.Ordinal).ToArray();
			}
			return null;
		}
	}

	[ClientPropertyName("hitHighlightedProperties")]
	[DefaultValue(null)]
	[ExtenderControlProperty]
	public string[] HitHighlightedProperties
	{
		get
		{
			if (base.AppManager != null && base.AppManager.QueryGroups.TryGetValue(QueryGroupName, out var value) && value != null && value.Displays != null && value.Displays.Count > 0)
			{
				IEnumerable<string[]> all = from d in value.Displays
					where d != null && d is ResultScriptWebPart
					select (d as ResultScriptWebPart).HitHighlightedProperties;
				IEnumerable<string> source = ScriptWebPart.Union(all, StringComparer.Ordinal);
				return source.ToArray();
			}
			return null;
		}
	}

	[ClientPropertyName("contextualScopeUrl")]
	[DefaultValue("")]
	[ExtenderControlProperty]
	public string ContextualScopeUrl
	{
		get
		{
			if (ScopeResultsToCurrentSite)
			{
				return base.AppManager.States["contextUrl"] as string;
			}
			if (!IgnoreContextualScope)
			{
				Microsoft.Office.Server.Search.WebControls.KeywordQueryReader instance = Microsoft.Office.Server.Search.WebControls.KeywordQueryReader.GetInstance(Page);
				if (instance != null && !string.IsNullOrEmpty(instance.ContextualScopeUrl))
				{
					return instance.ContextualScopeUrl;
				}
			}
			return string.Empty;
		}
	}

	[ClientPropertyName("availableSorts")]
	[DefaultValue(null)]
	[ExtenderControlProperty]
	public ComplexResultSort[] AvailableSorts
	{
		get
		{
			if (base.AppManager != null && base.AppManager.QueryGroups.TryGetValue(QueryGroupName, out var value) && value != null && value.Displays != null && value.Displays.Count > 0)
			{
				IEnumerable<ComplexResultSort[]> all = from d in value.Displays
					where d != null && d is ResultScriptWebPart && (d as ResultScriptWebPart).ShowSortOptions
					select (d as ResultScriptWebPart).AvailableSorts;
				return ScriptWebPart.Union(all, null).ToArray();
			}
			return null;
		}
	}

	[ClientPropertyName("maxPagesAfterCurrent")]
	[DefaultValue(0)]
	[ExtenderControlProperty]
	public int MaxPagesAfterCurrent
	{
		get
		{
			if (base.AppManager != null && base.AppManager.QueryGroups.TryGetValue(QueryGroupName, out var value) && value != null && value.Displays != null && value.Displays.Count > 0)
			{
				return value.Displays.Select((DisplayScriptWebPart cur) => cur as ResultScriptWebPart).Max((ResultScriptWebPart cur) => cur?.MaxPagesAfterCurrent ?? 0);
			}
			return 0;
		}
	}

	[ClientPropertyName("fallbackLanguage")]
	[DefaultValue(-1)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public int FallbackLanguage
	{
		get
		{
			return fallbackLanguage;
		}
		set
		{
			fallbackLanguage = value;
		}
	}

	[ClientPropertyName("fallbackRankingModelID")]
	[DefaultValue("")]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public string FallbackRankingModelID
	{
		get
		{
			return fallbackRankingModelID;
		}
		set
		{
			Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.DemandPermission();
			if (Microsoft.Office.Server.Search.DataVerification.IsValidGuidString(value))
			{
				fallbackRankingModelID = value;
			}
		}
	}

	[ClientPropertyName("enableStemming")]
	[DefaultValue(true)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool EnableStemming
	{
		get
		{
			return enableStemming;
		}
		set
		{
			enableStemming = value;
		}
	}

	[ClientPropertyName("enablePhonetic")]
	[DefaultValue(false)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool EnablePhonetic
	{
		get
		{
			return enablePhonetic;
		}
		set
		{
			enablePhonetic = value;
		}
	}

	[ClientPropertyName("enableNicknames")]
	[DefaultValue(false)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool EnableNicknames
	{
		get
		{
			return enableNicknames;
		}
		set
		{
			enableNicknames = value;
		}
	}

	[ClientPropertyName("enableInterleaving")]
	[DefaultValue(true)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool EnableInterleaving
	{
		get
		{
			return enableInterleaving;
		}
		set
		{
			enableInterleaving = value;
		}
	}

	[ClientPropertyName("enableQueryRules")]
	[DefaultValue(true)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool EnableQueryRules
	{
		get
		{
			return enableQueryRules;
		}
		set
		{
			enableQueryRules = value;
		}
	}

	[ClientPropertyName("enableOrderingHitHighlightedProperty")]
	[DefaultValue(false)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool EnableOrderingHitHighlightedProperty
	{
		get
		{
			return enableOrderingHitHighlightedProperty;
		}
		set
		{
			enableOrderingHitHighlightedProperty = value;
		}
	}

	[ClientPropertyName("hitHighlightedMultivaluePropertyLimit")]
	[DefaultValue(-1)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public int HitHighlightedMultivaluePropertyLimit
	{
		get
		{
			return hitHighlightedMultivaluePropertyLimit;
		}
		set
		{
			hitHighlightedMultivaluePropertyLimit = value;
		}
	}

	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool IgnoreContextualScope
	{
		get
		{
			return ignoreContextualScope;
		}
		set
		{
			ignoreContextualScope = value;
		}
	}

	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool ScopeResultsToCurrentSite
	{
		get
		{
			return scopeResultsToCurrentSite;
		}
		set
		{
			scopeResultsToCurrentSite = value;
		}
	}

	[ClientPropertyName("trimDuplicates")]
	[DefaultValue(true)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool TrimDuplicates
	{
		get
		{
			return trimDuplicates;
		}
		set
		{
			trimDuplicates = value;
		}
	}

	[ClientPropertyName("properties")]
	[DefaultValue(null)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public Dictionary<string, object> Properties
	{
		get
		{
			if (propertyBag == null)
			{
				propertyBag = new Dictionary<string, object>();
			}
			return propertyBag;
		}
		set
		{
			propertyBag = value;
		}
	}

	[DefaultValue(null)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public string PropertiesJson
	{
		get
		{
			return base.ScriptSerializer.Serialize(Properties);
		}
		set
		{
			Properties = ScriptDeserialize<Dictionary<string, object>>(value);
		}
	}

	[ClientPropertyName("clientType")]
	[DefaultValue("")]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public string ClientType
	{
		get
		{
			return clientType;
		}
		set
		{
			clientType = value;
		}
	}

	[ClientPropertyName("updateAjaxNavigate")]
	[DefaultValue(true)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool UpdateAjaxNavigate
	{
		get
		{
			return updateAjaxNavigate;
		}
		set
		{
			updateAjaxNavigate = value;
		}
	}

	[ClientPropertyName("summaryLength")]
	[DefaultValue(180)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public int SummaryLength
	{
		get
		{
			return summaryLength;
		}
		set
		{
			summaryLength = value;
		}
	}

	[ClientPropertyName("desiredSnippetLength")]
	[DefaultValue(90)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public int DesiredSnippetLength
	{
		get
		{
			return desiredSnippetLength;
		}
		set
		{
			desiredSnippetLength = value;
		}
	}

	[ClientPropertyName("personalizedQuery")]
	[DefaultValue(false)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool PersonalizedQuery
	{
		get
		{
			if (string.Equals(SourceID, "B09A7990-05EA-4AF9-81EF-EDFAB16C4E31", StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
			return personalizedQuery;
		}
		set
		{
			personalizedQuery = value;
		}
	}

	[ClientPropertyName("fallbackRefinementFilters")]
	[DefaultValue(null)]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public List<RefinementCategory> FallbackRefinementFilters
	{
		get
		{
			return fallbackRefinementFilters;
		}
		set
		{
			fallbackRefinementFilters = value;
		}
	}

	public override bool DelayLoadTemplateScripts => EffectiveAsynchronousResultRetrieval;

	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public bool IgnoreStaleServerQuery
	{
		get
		{
			return ignoreStaleServerQuery;
		}
		set
		{
			ignoreStaleServerQuery = value;
		}
	}

	[ClientPropertyName("timeZoneId")]
	[DefaultValue(-1)]
	[ExtenderControlProperty]
	public int TimeZoneId
	{
		get
		{
			if (timeZoneId == -1)
			{
				timeZoneId = ((int?)Microsoft.Office.Server.Search.WebControls.SearchCommon.GetCurrentTimeZone()?.ID) ?? (-1);
			}
			return timeZoneId;
		}
	}

	public event QueryIssuingEventHandler QueryIssuing;

	protected override void OnInit(EventArgs e)
	{
		using (new Microsoft.Office.Server.Search.WebControls.SearchUXMonitoredScope(this, "DataProviderScriptWebPart::OnInit"))
		{
			if (base.AppManager != null)
			{
				if (!base.SkipUserPreferenceFetching)
				{
					base.AppManager.FetchServiceAppSettings();
				}
				SearchSessionID = base.AppManager.SearchSessionID;
				if (IgnoreStaleServerQuery)
				{
					IsQueryStale = base.AppManager.IsQueryStale(Page);
				}
			}
			base.OnInit(e);
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		using (new Microsoft.Office.Server.Search.WebControls.SearchUXMonitoredScope(this, "DataProviderScriptWebPart::OnLoad"))
		{
			if (string.IsNullOrEmpty(base.RenderTemplateId))
			{
				base.RenderTemplateId = "DefaultDataProvider";
			}
			SPPageContentManager.RegisterStartupScript(Page, GetType(), "HideDataProvider" + base.Qualifier, string.Format("var sdp{0}=$get('WebPart{0}');\r\n                            if (sdp{0} != null) {{ // webpart body div\r\n                                sdp{0} = sdp{0}.parentNode;\r\n                                if (sdp{0} != null) {{ // webpart div\r\n                                    sdp{0}.className='display-none';\r\n                                }}\r\n                            }}", base.Qualifier));
			base.OnLoad(e);
			if (!RenderOnServer && !EffectiveAsynchronousResultRetrieval && Active && SendContentBeforeQuery && Page is IFlushSupportedPage { CanUseAfterFlush: not false } flushSupportedPage)
			{
				flushSupportedPage.AfterFlushHandlers += AfterFlushQueryHandler;
				InitialResultRef = ClientID + "results";
			}
		}
	}

	protected override void Render(HtmlTextWriter writer)
	{
		using (new Microsoft.Office.Server.Search.WebControls.SearchUXMonitoredScope(this, "DataProviderScriptWebPart::Render"))
		{
			base.Render(writer);
		}
	}

	protected override void RenderWebPart(HtmlTextWriter output)
	{
		using (new Microsoft.Office.Server.Search.WebControls.SearchUXMonitoredScope(this, "DataProviderScriptWebPart::RenderWebPart"))
		{
			base.RenderWebPart(output);
		}
	}

	protected override void RegisterFrameworkScript()
	{
		if (EffectiveAsynchronousResultRetrieval)
		{
			ScriptLink.RegisterScriptAfterUI(Page, "SP.Search.js", localizable: false);
		}
		else
		{
			ScriptLink.RegisterOnDemand(Page, "SP.Search.js", localizable: false);
		}
		base.RegisterFrameworkScript();
	}

	private string GetInitialResult()
	{
		using (new SPMonitoredScope("DataProviderScriptWebPart.GetInitialResult"))
		{
			try
			{
				if (base.AppManager != null && !EffectiveAsynchronousResultRetrieval && Active)
				{
					if (IsSharePointCrawler())
					{
						return "";
					}
					ResultTableCollection resultTableCollection = null;
					if (this.QueryIssuing != null)
					{
						QueryIssuingEventArgs e = new QueryIssuingEventArgs(this);
						using (new SPMonitoredScope("DataProviderScriptWebPart.OnQueryIssuing"))
						{
							this.QueryIssuing(this, e);
						}
						resultTableCollection = e.Result;
						if (resultTableCollection != null)
						{
							ULS.SendTraceTag(1632274u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Result provided by handler.");
						}
					}
					if (resultTableCollection == null)
					{
						using (new Microsoft.Office.Server.Search.WebControls.SearchUXMonitoredScope(this, "DataProviderScriptWebPart::GetSyncResult", isUITime: false))
						{
							resultTableCollection = base.AppManager.GetSyncResult(QueryGroupName);
						}
					}
					return JsonUtility.SerializeToJson(resultTableCollection);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1372801u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "Getting results failed: {0}", ex);
				ControlMessage fromException = ControlMessage.GetFromException(ex);
				if (fromException != null)
				{
					base.Messages.Add(fromException);
				}
				return base.ScriptSerializer.Serialize(fromException);
			}
		}
		return "";
	}

	private void AfterFlushQueryHandler(HtmlTextWriter writer)
	{
		string initialResult = GetInitialResult();
		writer.WriteLine("<script type='text/javascript'>//<![CDATA[");
		writer.WriteLine(string.Format(CultureInfo.InvariantCulture, "var {0}={1};", new object[2] { InitialResultRef, initialResult }));
		writer.WriteLine("// ]]></script>");
	}
}
