using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using Microsoft.Office.CompliancePolicy.Classification;
using Microsoft.Office.CompliancePolicy.ComplianceData;
using Microsoft.Office.CompliancePolicy.PolicyConfiguration;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.Office.RecordsManagement.SearchAndProcess;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public class SPSearchComplianceItemPagedReader : ComplianceItemPagedReader
{
	internal class ResourceRepository : IDisposable
	{
		internal class SiteRecord
		{
			public SPSite Site { get; private set; }

			public bool CloseSite { get; private set; }

			public SiteRecord(SPSite site, bool closeSite)
			{
				Site = site;
				CloseSite = closeSite;
			}
		}

		private bool disposed;

		private IDictionary<Guid, SiteRecord> siteRecords = new Dictionary<Guid, SiteRecord>();

		private ISet<SPWeb> webRecords = new HashSet<SPWeb>();

		public SPSite RecordSite(Guid siteId)
		{
			SPSite sPSite;
			if (siteRecords.TryGetValue(siteId, out var value))
			{
				sPSite = value.Site;
			}
			else
			{
				sPSite = new SPSite(siteId);
				siteRecords[siteId] = new SiteRecord(sPSite, closeSite: true);
			}
			return sPSite;
		}

		public SPSite RecordSite(SPSite site)
		{
			SPSite sPSite;
			if (siteRecords.TryGetValue(site.ID, out var value))
			{
				sPSite = value.Site;
			}
			else
			{
				sPSite = site;
				siteRecords[site.ID] = new SiteRecord(sPSite, closeSite: false);
			}
			return sPSite;
		}

		public void RecordWeb(SPWeb web)
		{
			if (!webRecords.Contains(web))
			{
				webRecords.Add(web);
			}
		}

		public void Dispose()
		{
			if (disposed)
			{
				return;
			}
			foreach (SPWeb webRecord in webRecords)
			{
				webRecord.Close();
			}
			foreach (KeyValuePair<Guid, SiteRecord> siteRecord in siteRecords)
			{
				SiteRecord value = siteRecord.Value;
				if (value.CloseSite)
				{
					value.Site.Close();
				}
			}
			siteRecords = new Dictionary<Guid, SiteRecord>();
			webRecords = new HashSet<SPWeb>();
			disposed = true;
		}
	}

	private static readonly ISet<string> DLPUnsupportedContentClasses = new HashSet<string>(new string[1] { "STS_ListItem_1310" }, StringComparer.OrdinalIgnoreCase);

	private SPComplianceItemContainer container;

	private IEnumerable<ComplianceItemContainer> exclusiveContainers;

	private ISearchEnumerator searchResults;

	private ISearchProvider searchProvider;

	internal static readonly string CreatedManagedProperty = "Created";

	internal static readonly string ModifiedManagedProperty = "LastModifiedTime";

	private bool disposed;

	private HashSet<string> searchProperties = SearchPropertyNames.DefaultProperties;

	private ISet<string> metadataNames = new HashSet<string>();

	private ResourceRepository resourceRepository = new ResourceRepository();

	public override string PageCookie => null;

	protected override bool EnableClientFiltering
	{
		get
		{
			if (base.EvaluationContext != null)
			{
				return base.EvaluationContext.ApplicationMode != PolicyApplicationMode.UnExecuteRule;
			}
			return false;
		}
	}

	public SPSearchComplianceItemPagedReader(SPComplianceItemContainer container)
		: this(container, null)
	{
	}

	public SPSearchComplianceItemPagedReader(SPComplianceItemContainer container, IEnumerable<ComplianceItemContainer> exclusiveContainers)
		: base(200)
	{
		if (container == null)
		{
			throw new ArgumentNullException("container");
		}
		if (!(container is SPListComplianceItemContainer) && !(container is SPSiteComplianceItemContainer) && !(container is SPTenantComplianceItemContainer))
		{
			throw new ArgumentException("Container type is not supported by sp paged reader: " + container.GetType().ToString());
		}
		if (exclusiveContainers != null && exclusiveContainers.Any((ComplianceItemContainer p) => p == null))
		{
			throw new ArgumentNullException("exclusiveContainers");
		}
		this.container = container;
		searchProvider = SearchAndProcessUtilities.GetSearchEngine(container.SearchContextWeb.Site);
		this.exclusiveContainers = exclusiveContainers;
	}

	public override IEnumerable<ComplianceItem> GetNextPage()
	{
		if (string.IsNullOrWhiteSpace(base.Query))
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, "Query:'{0}'", new object[1] { base.Query }));
		}
		if (base.PageSize <= 0)
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, "PageSize:{0}", new object[1] { base.PageSize }));
		}
		try
		{
			using (new SPMonitoredScope("SPSearchComplianceItemPagedReader:GetNextPage"))
			{
				SPSite sPSite = null;
				if (container is SPListComplianceItemContainer)
				{
					sPSite = ((SPListComplianceItemContainer)container).List.ParentWeb.Site;
				}
				else if (container is SPSiteComplianceItemContainer)
				{
					sPSite = ((SPSiteComplianceItemContainer)container).Site;
				}
				if (sPSite != null)
				{
					resourceRepository.RecordSite(sPSite);
				}
				if (searchResults == null)
				{
					SearchParameters searchParameters = new SearchParameters();
					searchParameters.KeywordQuery = base.Query;
					searchParameters.ContextualScopePath = container.SearchScopePath;
					searchParameters.EnableQueryRules = false;
					searchParameters.EnableStemming = false;
					searchParameters.SearchProperties = searchProperties;
					searchParameters.PageSize = base.PageSize;
					searchResults = searchProvider.PerformSearch(searchParameters, container.SearchContextWeb);
				}
				Lazy<List<ComplianceItem>> lazy = new Lazy<List<ComplianceItem>>(() => new List<ComplianceItem>());
				Stopwatch stopwatch = new Stopwatch();
				stopwatch.Start();
				int num = 0;
				int num2 = 0;
				while (num2 < base.PageSize && searchResults.MoveNext())
				{
					if (!searchResults.IsNull)
					{
						IDictionary<string, object> dictionary = searchResults.Current as IDictionary<string, object>;
						string contentClass = (string)dictionary["ContentClass"];
						if (!IsSupportedContentClass(contentClass))
						{
							num++;
							continue;
						}
						lazy.Value.Add(new SPListItemComplianceItem(dictionary, metadataNames, ConstructListItemFromSearchProperties));
						num2++;
					}
				}
				stopwatch.Stop();
				if (SPComplianceUtility.IsEnableClientFilteringForDARFlightEnabled() && EnableClientFiltering)
				{
					if (base.EvaluationContext.ApplicationMode == PolicyApplicationMode.ExecuteAction)
					{
						lazy.Value.RemoveAll((ComplianceItem x) => ShouldFilterComplianceItem(x));
					}
					else if (base.EvaluationContext.ApplicationMode == PolicyApplicationMode.UnExecuteAction)
					{
						lazy.Value.RemoveAll((ComplianceItem x) => !ShouldFilterComplianceItem(x));
					}
				}
				if (num > 0)
				{
					ULS.SendTraceTag(7627227u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SPSearchComplianceItemPagedReader: Skipped {0} search results because they were not list items, or were in unsupported lists.", num);
				}
				if (lazy.IsValueCreated)
				{
					ULS.SendTraceTag(4206818u, ULSCat.msoulscat_DLC_PerfOptics, ULSTraceLevel.Medium, OpticsUtility.GeneratePerfLog("IPSiteLevelPolicy", "SPSearchComplianceItemPagedReader", "GetNextPage", (int)stopwatch.ElapsedMilliseconds, string.Format(CultureInfo.InvariantCulture, "Number of Items Returned {0}", new object[1] { lazy.Value.Count })));
					return lazy.Value;
				}
				ULS.SendTraceTag(4206819u, ULSCat.msoulscat_DLC_PerfOptics, ULSTraceLevel.Medium, OpticsUtility.GeneratePerfLog("IPSiteLevelPolicy", "SPSearchComplianceItemPagedReader", "GetNextPage", (int)stopwatch.ElapsedMilliseconds, string.Format(CultureInfo.InvariantCulture, "Number of Items Returned {0}", new object[1] { 0 })));
				return null;
			}
		}
		catch (Exception ex)
		{
			throw new PolicyEvaluationTransientException(ex.Message, ex, isPerObjectException: false);
		}
	}

	internal SPListItem ConstructListItemFromSearchProperties(IDictionary<string, object> searchProperties)
	{
		SPListItem sPListItem = null;
		string text = (string)searchProperties["Path"];
		Guid siteId = Guid.Parse((string)searchProperties["SiteID"]);
		string text2 = (string)searchProperties["ContentClass"];
		try
		{
			SPSite sPSite = resourceRepository.RecordSite(siteId);
			SPWeb openedWeb = null;
			sPListItem = SearchAndProcessWIJD.GetListItemFromUrl(sPSite, new Uri(SPUrlUtility.CombineUrl(sPSite.Url, "/")), text, out openedWeb);
			resourceRepository.RecordWeb(openedWeb);
		}
		catch (FileNotFoundException ex)
		{
			ULS.SendTraceTag(7694349u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SPSearchComplianceItemPagedReader: FileNotFoundException exception when getting List Item from URL: {0}. ContentClass: {1}. Exception: {2}. Skipping item. This is very likely a deleted item not picked up by search.", text, text2, ex);
			throw;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(7694350u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "SPSearchComplianceItemPagedReader: Error getting List Item from URL: {0}. ContentClass: {1}. Exception: {2}. Skipping item", text, text2, ex2);
			throw;
		}
		if (sPListItem == null)
		{
			string text3 = $"SPSearchComplianceItemPagedReader: Unable to retrieve List Item from URL: {text}. ContentClass: {text2}. Skipping item";
			ULS.SendTraceTag(7694351u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, text3);
			throw new FileNotFoundException(text3);
		}
		Guid guid = Guid.Parse((string)searchProperties["UniqueId"]);
		if (guid != sPListItem.UniqueId)
		{
			string text4 = $"SPSearchComplianceItemPagedReader: Search result URL [{text}] has uniqueId [{guid}], which does not match the unique Id of the item at the URL [{sPListItem.UniqueId}]. Skipping item";
			ULS.SendTraceTag(7694352u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, text4);
			throw new FileNotFoundException(text4);
		}
		return sPListItem;
	}

	private bool IsSupportedContentClass(string contentClass)
	{
		if (string.IsNullOrWhiteSpace(contentClass))
		{
			return false;
		}
		if (!contentClass.StartsWith("STS_ListItem_", StringComparison.OrdinalIgnoreCase))
		{
			return false;
		}
		if (base.Scenario.HasValue)
		{
			PolicyScenario value = base.Scenario.Value;
			if (value == PolicyScenario.Dlp && DLPUnsupportedContentClasses.Contains(contentClass))
			{
				return false;
			}
		}
		return true;
	}

	private bool ShouldFilterComplianceItem(ComplianceItem item)
	{
		bool result = false;
		if (base.CustomizedCondition != null)
		{
			AndCondition andCondition = base.CustomizedCondition as AndCondition;
			foreach (Condition subCondition in andCondition.SubConditions)
			{
				if (subCondition.GetType() == typeof(NotCondition))
				{
					NotCondition notCondition = subCondition as NotCondition;
					if (notCondition.SubCondition.GetType() == typeof(SPIsMemberOfPredicate))
					{
						SPIsMemberOfPredicate sPIsMemberOfPredicate = notCondition.SubCondition as SPIsMemberOfPredicate;
						if (sPIsMemberOfPredicate.Property.Name.Equals("Item.SharedBy") && sPIsMemberOfPredicate.Evaluate(base.EvaluationContext))
						{
							result = true;
							break;
						}
					}
				}
				else if (subCondition.GetType() == typeof(SPIsMemberOfPredicate))
				{
					SPIsMemberOfPredicate sPIsMemberOfPredicate2 = subCondition as SPIsMemberOfPredicate;
					if (sPIsMemberOfPredicate2.Property.Name.Equals("Item.SharedBy") && !sPIsMemberOfPredicate2.Evaluate(base.EvaluationContext))
					{
						result = true;
						break;
					}
				}
			}
		}
		return result;
	}

	protected override string GenerateQuery()
	{
		if (base.CustomizedCondition == null)
		{
			base.Query = GenerateQuery((QueryPredicate)base.Condition);
			searchProperties = SearchPropertyNames.DefaultProperties;
		}
		else
		{
			base.Query = GenerateQueryFromCustomizedCondition(base.CustomizedCondition);
			metadataNames = new HashSet<string>();
			searchProperties = SPComplianceUtility.ExtractSearchPropertiesFromCondition(base.CustomizedCondition, metadataNames);
			searchProperties.UnionWith(SearchPropertyNames.DefaultProperties);
		}
		ULS.SendTraceTag(4206848u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "FeatureName={0} SPSearchComplianceItemPagedReader:GenerateQuery: {1}", "IPSiteLevelPolicy", base.Query);
		OnQueryReset();
		return base.Query;
	}

	internal string GenerateQueryFromCustomizedCondition(Condition customizedCondition)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (container is SPSiteComplianceItemContainer)
		{
			stringBuilder.Append($"(SiteID:\"{((SPSiteComplianceItemContainer)container).Site.ID}\")");
		}
		else
		{
			if (!(container is SPTenantComplianceItemContainer))
			{
				throw new NotSupportedException("Container type is not supported by customized condition: " + container.GetType());
			}
			if (SPGlobal.IsSPO)
			{
				stringBuilder.Append($"(SiteGroup:\"{SPComplianceUtility.LogicalWorkloadSearchValueMapping[container.Workload]}\")");
			}
			else
			{
				stringBuilder.Append(string.Format("({0})", string.Join(" OR ", SPComplianceUtility.LogicalWorkloadSearchValueMapping.Values.Select((string p) => "SiteGroup:\"" + p + "\""))));
			}
			if (exclusiveContainers != null && exclusiveContainers.Any() && SPComplianceUtility.IsIPDlpExceptionLocationFlightEnabled())
			{
				stringBuilder.Append(string.Format(" AND (NOT ({0}))", string.Join(" OR ", exclusiveContainers.Select((ComplianceItemContainer p) => $"(SiteID:\"{((SPSiteComplianceItemContainer)p).Site.ID}\")"))));
			}
		}
		string value = KqlHelpers.GenerateKqlQuery(customizedCondition, SPComplianceUtility.CommonQueryParameterToSharePointQueryParameterMapping, SPComplianceUtility.CommonQueryParameterToSharePointQueryParameterValueMapping, new ClassificationRuleStoreImpl());
		if (!string.IsNullOrWhiteSpace(value))
		{
			stringBuilder.Append(" AND (");
			stringBuilder.Append(value);
			stringBuilder.Append(")");
		}
		if (!SPGlobal.IsSPO)
		{
			stringBuilder.Append($" AND (WebApplicationId:\"{container.WebApplicationId}\")");
		}
		return stringBuilder.ToString();
	}

	private static string GenerateQuery(QueryPredicate condition)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (condition != null && condition.SubCondition != null)
		{
			GenerateQuery(condition.SubCondition, stringBuilder);
		}
		return stringBuilder.ToString();
	}

	private static void GenerateQuery(Condition condition, StringBuilder query)
	{
		if (condition is GreaterThanPredicate)
		{
			GreaterThanPredicate greaterThanPredicate = condition as GreaterThanPredicate;
			string name = greaterThanPredicate.Property.Name;
			int value = (int)greaterThanPredicate.Value.ParsedValue;
			GetBackDate(name, value, out var backDate, out var fieldName);
			if (string.IsNullOrEmpty(fieldName))
			{
				ULS.SendTraceTag(4297109u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "SPSearchComplianceItemPagedReader:Property cannot be translated to Field name");
				throw new SPException("Property cannot be translated to Field name");
			}
			string text = "<";
			query.AppendFormat(CultureInfo.InvariantCulture, "{0}{1}\"{2}\"", new object[3]
			{
				fieldName,
				text,
				backDate.ToString()
			});
			query.AppendFormat(CultureInfo.InvariantCulture, " AND (ContentClass:STS_ListItem_DocumentLibrary OR ContentClass:STS_ListItem_MySiteDocumentLibrary)");
		}
	}

	private static void GetBackDate(string propertyName, int value, out DateTime backDate, out string fieldName)
	{
		fieldName = string.Empty;
		backDate = DateTime.MinValue;
		DateTime utcNow = DateTime.UtcNow;
		switch (propertyName)
		{
		case "Item.AgeInDays":
			backDate = utcNow.AddDays(-value);
			fieldName = CreatedManagedProperty;
			break;
		case "Item.AgeInMonths":
			backDate = utcNow.AddMonths(-value);
			fieldName = CreatedManagedProperty;
			break;
		case "Item.AgeInYears":
			backDate = utcNow.AddYears(-value);
			fieldName = CreatedManagedProperty;
			break;
		case "Item.ModifiedAgeInDays":
			backDate = utcNow.AddDays(-value);
			fieldName = ModifiedManagedProperty;
			break;
		case "Item.ModifiedAgeInMonths":
			backDate = utcNow.AddMonths(-value);
			fieldName = ModifiedManagedProperty;
			break;
		case "Item.ModifiedAgeInYears":
			backDate = utcNow.AddYears(-value);
			fieldName = ModifiedManagedProperty;
			break;
		}
	}

	protected void OnQueryReset()
	{
		searchResults = null;
	}

	protected override void Dispose(bool disposing)
	{
		if (!disposed)
		{
			if (disposing)
			{
				resourceRepository.Dispose();
				resourceRepository = new ResourceRepository();
			}
			disposed = true;
		}
	}
}
