using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Provides access to the search scope management system for Enterprise Search.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class Scopes : ScopesManager
{
	private Microsoft.Office.Server.Search.Administration.ScopesDatabase scopesDatabase;

	internal SearchServiceApplication searchApplication;

	private Microsoft.Office.Server.Search.Administration.ConsumerCollection consumers;

	internal SearchServiceApplication Parent => searchApplication;

	protected override string LogPrefix => $"'{searchApplication.DisplayName}', scopes manager: ";

	/// <summary>Gets or sets the type of schedule for scope compilation.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.ScopesCompilationScheduleType" /> enumeration specifying the scope compilation schedule type.</returns>
	public override ScopesCompilationScheduleType CompilationScheduleType
	{
		get
		{
			EnsurePopulated();
			return compilationScheduleType;
		}
		set
		{
			ThrowIfNotAdmin();
			ScopesManager.ThrowIfInvalidScopesCompilationScheduleType(value, "CompilationScheduleType");
			ULS.SendTraceTag(1684878642u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "setting compilation type to '{0}'", Enum.GetName(typeof(ScopesCompilationScheduleType), value));
			EnsurePopulated();
			if (value != compilationScheduleType)
			{
				isChanged = true;
				compilationScheduleType = value;
			}
		}
	}

	/// <summary>Gets all of the search scopes for the Shared Service Provider.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeCollection" /> object representing the collection of search scopes.</returns>
	public override ScopeCollection AllScopes => scopes;

	/// <summary>Gets all the display groups for the Shared Service Provider.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.DisplayGroupCollection" /> object representing the collection of display groups.</returns>
	public override ScopeDisplayGroupCollection AllDisplayGroups => displayGroups;

	internal override Microsoft.Office.Server.Search.Administration.ConsumerCollection Consumers
	{
		get
		{
			if (consumers == null)
			{
				consumers = new Microsoft.Office.Server.Search.Administration.ConsumerCollection(this);
			}
			return consumers;
		}
	}

	internal override string SearchApplicationDisplayName => searchApplication.DisplayName;

	internal override IDictionary<string, ManagedPropertyInfo> ManagedPropertiesByName
	{
		get
		{
			EnsureProperties();
			return managedPropertiesByName;
		}
	}

	internal override IDictionary<int, ManagedPropertyInfo> ManagedPropertiesById
	{
		get
		{
			EnsureProperties();
			return managedPropertiesById;
		}
	}

	internal override string SearchApplicationName => searchApplication.Name;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.Scopes" /> class.</summary>
	/// <param name="searchContext">A <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> object that represents the search service for a specific Shared Service Provider.</param>
	[Obsolete("This constructor is deprecated now.")]
	public Scopes(SearchContext searchContext)
	{
		if (searchContext == null || searchContext.SearchApplication == null)
		{
			throw new ArgumentException("searchContext");
		}
		Initialize(searchContext.SearchApplication);
	}

	public Scopes(SearchServiceApplication searchApplication)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(searchApplication, "searchApplication");
		Initialize(searchApplication);
	}

	internal override void OnConsumerDeleted(Microsoft.Office.Server.Search.Administration.Consumer consumer)
	{
		base.OnConsumerDeleted(consumer);
	}

	private void Initialize(SearchServiceApplication searchApplication)
	{
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ThrowIfConnectorSearchApplication(searchApplication);
		try
		{
			this.searchApplication = searchApplication;
			scopesDatabase = new Microsoft.Office.Server.Search.Administration.ScopesDatabase(this.searchApplication);
			scopes = new ScopeCollection(this);
			displayGroups = new ScopeDisplayGroupCollection(this);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1684878641u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Monitorable, LogPrefix + "could not create due to exception in constructor: " + ex.Message);
			throw;
		}
	}

	protected override void Populate()
	{
		InitializeDetails(scopesDatabase.GetScopesManagerInfo());
	}

	protected override void Refresh()
	{
		InitializeVolatileDetails(scopesDatabase.GetVolatileScopesManagerInfo());
	}

	private void ThrowIfNotAdmin()
	{
		throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ScopeOperationObsolete));
	}

	private void EnsureProperties()
	{
		if (managedPropertiesById != null)
		{
			return;
		}
		managedPropertiesById = new Dictionary<int, ManagedPropertyInfo>();
		managedPropertiesByName = new Dictionary<string, ManagedPropertyInfo>();
		Schema schema = new Schema(searchApplication);
		foreach (ManagedProperty allManagedProperty in schema.AllManagedProperties)
		{
			ManagedPropertyInfo managedPropertyInfo = new ManagedPropertyInfo(allManagedProperty);
			IDictionary<int, ManagedPropertyInfo> dictionary = managedPropertiesById;
			int pid = managedPropertyInfo.Pid;
			ManagedPropertyInfo value = (managedPropertiesByName[managedPropertyInfo.Name] = managedPropertyInfo);
			dictionary[pid] = value;
		}
	}

	/// <summary>Updates the Shared Service Provider's scope system with any changes made.</summary>
	public override void Update()
	{
		ThrowIfNotAdmin();
		ULS.SendTraceTag(1684878643u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "updating");
		if (isChanged)
		{
			ScopesManagerInfo scopesManagerInfo = new ScopesManagerInfo();
			scopesManagerInfo.CompilationScheduleType = compilationScheduleType;
			scopesManagerInfo.CustomCompilationSchedule = customCompilationSchedule;
			scopesDatabase.SetScopesManagerInfo(scopesManagerInfo);
			isChanged = false;
		}
	}

	/// <summary>Returns the global scope with the specified name.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.Scope" /> object representing the specified search scope.</returns>
	/// <param name="name">A string containing the scope name.</param>
	public override Scope GetSharedScope(string name)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(name, "name", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, ScopesManager.MaxCharactersInName);
		int scopeIDFromName = scopesDatabase.GetScopeIDFromName("shared", name);
		return AllScopes[scopeIDFromName];
	}

	/// <summary>Returns the site-level scope with the specified name, from the specified site.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.Scope" /> object representing the specified search scope.</returns>
	/// <param name="siteUrl">A System.Uri object representing the site URL.</param>
	/// <param name="name"></param>
	public override Scope GetScope(Uri siteUrl, string name)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(name, "name", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, ScopesManager.MaxCharactersInName);
		string asConsumerName = Microsoft.Office.Server.Search.Administration.Consumer.GetAsConsumerName(siteUrl);
		int scopeIDFromName = scopesDatabase.GetScopeIDFromName(asConsumerName, name);
		return AllScopes[scopeIDFromName];
	}

	internal override IEnumerable GetScopesForConsumer(string consumerName)
	{
		List<ScopeInfo> scopesForConsumer = scopesDatabase.GetScopesForConsumer(consumerName);
		return PruneScopeList(scopesForConsumer);
	}

	/// <summary>Returns an enumerator to access the collection of scopes for a specified site.</summary>
	/// <returns>A System.Collections.IEnumerator object.</returns>
	/// <param name="siteUrl">A System.Uri object representing the site URL.</param>
	public override IEnumerable GetScopesForSite(Uri siteUrl)
	{
		string asConsumerName = Microsoft.Office.Server.Search.Administration.Consumer.GetAsConsumerName(siteUrl);
		List<ScopeInfo> scopesForConsumer = scopesDatabase.GetScopesForConsumer(asConsumerName);
		PopulateScopeInfoUrls(scopesForConsumer);
		return PruneScopeList(scopesForConsumer);
	}

	/// <param name="siteUrl">A System.Uri object representing the site URL.</param>
	public override IEnumerable GetUnusedScopesForSite(Uri siteUrl)
	{
		string asConsumerName = Microsoft.Office.Server.Search.Administration.Consumer.GetAsConsumerName(siteUrl);
		List<ScopeInfo> unusedScopesForConsumer = scopesDatabase.GetUnusedScopesForConsumer(asConsumerName);
		PopulateScopeInfoUrls(unusedScopesForConsumer);
		return PruneScopeList(unusedScopesForConsumer);
	}

	/// <summary>Returns the display group with the specified name, from the specified site. </summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeDisplayGroup" /> object representing the specified display group. </returns>
	/// <param name="siteUrl">A System.Uri object representing the site URL.</param>
	/// <param name="name">A string containing the display group name.</param>
	public override ScopeDisplayGroup GetDisplayGroup(Uri siteUrl, string name)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(name, "name", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, ScopesManager.MaxCharactersInName);
		string asConsumerName = Microsoft.Office.Server.Search.Administration.Consumer.GetAsConsumerName(siteUrl);
		int displayGroupIDFromName = scopesDatabase.GetDisplayGroupIDFromName(asConsumerName, name);
		return AllDisplayGroups[displayGroupIDFromName];
	}

	internal override ScopeDisplayGroup GetDisplayGroup(Uri siteUrl, int id)
	{
		string asConsumerName = Microsoft.Office.Server.Search.Administration.Consumer.GetAsConsumerName(siteUrl);
		ScopeDisplayGroup scopeDisplayGroup = AllDisplayGroups[id];
		if (scopeDisplayGroup == null)
		{
			ULS.SendTraceTag(1885208u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "Could not find group with ID '{0}'", id);
			return null;
		}
		if (scopeDisplayGroup.owner == null)
		{
			ULS.SendTraceTag(1885209u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "Group with ID '{0}' does not have a owner", id);
			return null;
		}
		if (scopeDisplayGroup.owner.Name == asConsumerName)
		{
			ULS.SendTraceTag(1885210u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, LogPrefix + "Found group '{0}' with ID '{1}' for consumer '{2}'.", scopeDisplayGroup.Name, id, scopeDisplayGroup.owner.Name);
			return scopeDisplayGroup;
		}
		return null;
	}

	internal override IEnumerable GetDisplayGroupsForConsumer(string consumerName)
	{
		List<DisplayGroupInfo> displayGroupsForConsumer = scopesDatabase.GetDisplayGroupsForConsumer(consumerName);
		return PruneDisplayGroupList(displayGroupsForConsumer);
	}

	internal override bool CheckViewRights(Scope scope)
	{
		return true;
	}

	/// <summary>Returns an enumerator to access the collection of display groups for a specified site.</summary>
	/// <returns>A System.Collections.IEnumerator object.</returns>
	/// <param name="siteUrl">A System.Uri object representing the site URL.</param>
	public override IEnumerable GetDisplayGroupsForSite(Uri siteUrl)
	{
		string asConsumerName = Microsoft.Office.Server.Search.Administration.Consumer.GetAsConsumerName(siteUrl);
		List<DisplayGroupInfo> displayGroupsForConsumer = scopesDatabase.GetDisplayGroupsForConsumer(asConsumerName);
		PopulateDisplayGroupInfoUrls(displayGroupsForConsumer);
		return PruneDisplayGroupList(displayGroupsForConsumer);
	}

	/// <summary>Starts the scope compilation process.</summary>
	public override void StartCompilation()
	{
		ULS.SendTraceTag(1684878644u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, LogPrefix + "starting scope compilation");
		scopesDatabase.StartScopesCompilation();
	}

	/// <summary>Returns an enumerator to access the collection of global search scopes for a Shared Service Provider.</summary>
	/// <returns>A System.Collections.IEnumerator object.</returns>
	public override IEnumerable GetSharedScopes()
	{
		List<ScopeInfo> scopesForConsumer = scopesDatabase.GetScopesForConsumer("shared");
		PopulateScopeInfoUrls(scopesForConsumer);
		return PruneScopeList(scopesForConsumer);
	}

	internal override int GetScopesCount()
	{
		return scopesDatabase.GetScopesCount();
	}

	internal override int GetVisibleScopesCount()
	{
		return scopesDatabase.GetVisibleScopesCount();
	}

	internal override void AddScope(Scope scope)
	{
		if (scope.OwningSite != null)
		{
			SiteSettings.ThrowIfUpgraded(scope.OwningSite, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ScopeOperationObsolete));
		}
		int statusCode;
		int id = scopesDatabase.AddScope(new ScopeInfo(scope), out statusCode);
		switch (statusCode)
		{
		case 1:
			throw new DeletedConcurrencyException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SiteCollection_Name),
				(scope.owner != null) ? scope.owner.Name : string.Empty
			}));
		case 2627:
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DuplicateNameException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.A_Scope_Name),
				scope.Name
			}));
		default:
			throw new ArgumentException(scope.Name);
		case 0:
			scope.id = id;
			break;
		}
	}

	internal override IDictionary<int, Scope> GetScopesInfo()
	{
		Dictionary<int, Scope> dictionary = new Dictionary<int, Scope>();
		List<ScopeInfo> scopesInfo = scopesDatabase.GetScopesInfo();
		PopulateScopeInfoUrls(scopesInfo);
		foreach (ScopeInfo item in scopesInfo)
		{
			Scope scope = ConstructScopeFromScopeInfo(item);
			dictionary.Add(scope.ID, scope);
		}
		return dictionary;
	}

	internal override ICollection GetContainingDisplayGroups(Scope scope)
	{
		List<int> containingDisplayGroups = scopesDatabase.GetContainingDisplayGroups(scope.ID);
		List<ScopeDisplayGroup> list = new List<ScopeDisplayGroup>();
		foreach (int item in containingDisplayGroups)
		{
			list.Add(AllDisplayGroups[item]);
		}
		return list;
	}

	internal override void DropScope(Scope scope)
	{
		AllDisplayGroups.RemoveScope(scope);
		AllScopes.Remove(scope);
		scopesDatabase.DropScope(scope.ID);
	}

	internal override void SetScopeInfo(Scope scope)
	{
		ScopeInfo scopeInfo = new ScopeInfo(scope);
		scopesDatabase.SetScopeInfo(scopeInfo);
		if (scopeInfo.IsDeleted)
		{
			DeletedConcurrencyException ex = new DeletedConcurrencyException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Scope_Name),
				string.IsNullOrEmpty(scope.Name) ? ((object)scope.ID) : scope.Name
			}));
			scope.isDeleted = true;
			throw ex;
		}
	}

	internal override void GetScopeInfo(Scope scope)
	{
		ScopeInfo scopeInfo = scopesDatabase.GetScopeInfo(scope.ID);
		SetScopeInfoOnScope(scope, scopeInfo);
	}

	internal override void GetVolatileScopeInfo(Scope scope)
	{
		ScopeInfo volatileScopeInfo = scopesDatabase.GetVolatileScopeInfo(scope.ID);
		if (volatileScopeInfo.IsDeleted)
		{
			DeletedConcurrencyException ex = new DeletedConcurrencyException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Scope_Name),
				string.IsNullOrEmpty(scope.Name) ? scope.ID.ToString() : scope.Name
			}));
			scope.isDeleted = true;
			throw ex;
		}
		scope.compilationState = volatileScopeInfo.CompilationState;
		if (volatileScopeInfo.LastCompilationTime > DateTime.MinValue)
		{
			scope.lastCompilationTime = volatileScopeInfo.LastCompilationTime;
		}
	}

	internal override int GetRulesCount(Scope scope)
	{
		int statusCode;
		int rulesCount = scopesDatabase.GetRulesCount(scope.ID, out statusCode);
		if (statusCode != 0)
		{
			DeletedConcurrencyException ex = new DeletedConcurrencyException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Scope_Name),
				string.IsNullOrEmpty(scope.Name) ? scope.ID.ToString() : scope.Name
			}));
			scope.isDeleted = true;
			throw ex;
		}
		return rulesCount;
	}

	internal override ScopeRule GetRuleInfo(Scope scope, int id)
	{
		int statusCode;
		List<RuleInfo> rulesInfo = scopesDatabase.GetRulesInfo(scope.ID, out statusCode);
		if (rulesInfo != null)
		{
			foreach (RuleInfo item in rulesInfo)
			{
				if (item != null && item.Id == id)
				{
					return ConstructRuleFromRuleInfo(scope, item, id);
				}
			}
		}
		return null;
	}

	internal override void AddRule(ScopeRule rule)
	{
		rule.id = scopesDatabase.AddRule(new RuleInfo(rule), rule.Scope.ID);
		rule.isBacked = true;
	}

	internal override IDictionary<int, ScopeRule> GetRulesInfo(Scope scope)
	{
		int statusCode;
		List<RuleInfo> rulesInfo = scopesDatabase.GetRulesInfo(scope.ID, out statusCode);
		return GetRulesInfo(scope, rulesInfo, statusCode);
	}

	internal override void DropRule(ScopeRule rule)
	{
		scopesDatabase.DropRule(rule.ID);
	}

	internal override void SetRuleInfo(ScopeRule rule)
	{
		RuleInfo ruleInfo = new RuleInfo(rule);
		scopesDatabase.SetRuleInfo(ruleInfo);
		if (ruleInfo.IsDeleted)
		{
			DeletedConcurrencyException ex = new DeletedConcurrencyException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ScopeRule_Name),
				ruleInfo.Id
			}));
			throw ex;
		}
	}

	internal override int GetDisplayGroupsCount()
	{
		return scopesDatabase.GetDisplayGroupsCount();
	}

	internal override void AddDisplayGroup(ScopeDisplayGroup displayGroup)
	{
		DisplayGroupInfo displayGroupInfo = new DisplayGroupInfo(displayGroup);
		int statusCode;
		int id = scopesDatabase.AddDisplayGroup(displayGroupInfo, out statusCode);
		switch (statusCode)
		{
		case 1:
		{
			DeletedConcurrencyException ex = new DeletedConcurrencyException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ObjectNotFoundException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SiteCollection_Name),
				displayGroup.owner.Name
			}));
			displayGroup.isDeleted = true;
			throw ex;
		}
		case 2627:
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DuplicateNameException_FormatMessage), new object[2]
			{
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.A_ScopeDisplayGroup_Name),
				displayGroup.Name
			}));
		default:
			throw new ArgumentException(displayGroup.owner.Name);
		case 0:
			displayGroup.id = id;
			break;
		}
	}

	internal override IDictionary<int, ScopeDisplayGroup> GetDisplayGroupsInfo()
	{
		Dictionary<int, ScopeDisplayGroup> dictionary = new Dictionary<int, ScopeDisplayGroup>();
		List<DisplayGroupInfo> displayGroupsInfo = scopesDatabase.GetDisplayGroupsInfo();
		PopulateDisplayGroupInfoUrls(displayGroupsInfo);
		foreach (DisplayGroupInfo item in displayGroupsInfo)
		{
			ScopeDisplayGroup scopeDisplayGroup = ConstructDisplayGroupFromInfo(item);
			dictionary.Add(scopeDisplayGroup.ID, scopeDisplayGroup);
		}
		return dictionary;
	}

	internal override void DropDisplayGroup(ScopeDisplayGroup displayGroup)
	{
		scopesDatabase.DropDisplayGroup(displayGroup.ID);
	}

	internal override void SetDisplayGroupInfo(ScopeDisplayGroup displayGroup)
	{
		scopesDatabase.SetDisplayGroupInfo(new DisplayGroupInfo(displayGroup));
	}

	internal override void SetDisplayGroupListInfo(ScopeDisplayGroup displayGroup)
	{
		scopesDatabase.SetDisplayGroupListInfo(displayGroup.ID, displayGroup.scopeIDs);
	}

	internal override void GetDisplayGroupInfo(ScopeDisplayGroup displayGroup)
	{
		DisplayGroupInfo displayGroupInfo = scopesDatabase.GetDisplayGroupInfo(displayGroup.ID);
		SetDisplayGroupDetails(displayGroup, displayGroupInfo);
	}

	internal override List<int> GetDisplayGroupListInfo(ScopeDisplayGroup displayGroup)
	{
		return scopesDatabase.GetDisplayGroupListInfo(displayGroup.ID);
	}

	internal override void DeleteConsumer(Microsoft.Office.Server.Search.Administration.Consumer consumer)
	{
		scopesDatabase.DropConsumer(consumer.Name);
	}

	internal override IList<string> GetConsumers()
	{
		return scopesDatabase.GetConsumers();
	}

	internal override Microsoft.Office.Server.Search.Administration.Consumer AddConsumer(string consumerName, Microsoft.Office.Server.Search.Administration.ConsumerCollection owningCollection)
	{
		int num = scopesDatabase.AddConsumer(consumerName);
		Microsoft.Office.Server.Search.Administration.Consumer consumer = null;
		try
		{
			consumer = new Microsoft.Office.Server.Search.Administration.Consumer(consumerName, owningCollection, this);
			if (num != 1)
			{
				OnConsumerAdded(consumer);
			}
		}
		catch (Exception)
		{
			consumer?.Delete();
			throw;
		}
		return consumer;
	}

	internal override void CheckSearchAdministrationRights()
	{
		Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSearchAdmin(searchApplication);
	}

	internal override int GetScopeRowCount(Scope scope)
	{
		using KeywordQuery keywordQuery = new KeywordQuery(searchApplication);
		keywordQuery.SelectProperties.Add("docid");
		keywordQuery.QueryProperties.Sid = WindowsIdentity.GetCurrent().User.ToString();
		using (SPSite sPSite = scope.OwningSite)
		{
			keywordQuery.QueryProperties.SiteId = sPSite?.ID ?? Guid.Empty;
		}
		keywordQuery.QueryProperties.QueryText = "scope:'" + ScopesManager.EncodeForUseAsQueryLiteral(scope.Name) + "'";
		keywordQuery.QueryProperties.ResultTypes = ResultType.RelevantResults;
		ResultTableCollection resultTableCollection = keywordQuery.Execute();
		return resultTableCollection[ResultType.RelevantResults].TotalRows;
	}

	internal override int GetUrlRuleCount(UrlScopeRule scopeRule)
	{
		using KeywordQuery keywordQuery = new KeywordQuery(searchApplication);
		keywordQuery.SelectProperties.Add("docid");
		keywordQuery.QueryProperties.Sid = WindowsIdentity.GetCurrent().User.ToString();
		keywordQuery.QueryProperties.QueryText = "path:'" + ScopesManager.EncodeForUseAsQueryLiteral(scopeRule.MatchingString) + "'";
		keywordQuery.QueryProperties.ResultTypes = ResultType.RelevantResults;
		ResultTableCollection resultTableCollection = keywordQuery.Execute();
		return resultTableCollection[ResultType.RelevantResults].TotalRows;
	}

	internal override int GetPropertyQueryRuleCount(PropertyQueryScopeRule scopeRule)
	{
		using KeywordQuery keywordQuery = new KeywordQuery(searchApplication);
		new Schema(searchApplication);
		StringBuilder stringBuilder = new StringBuilder();
		keywordQuery.SelectProperties.Add("docid");
		stringBuilder.Append(scopeRule.Property.Name);
		if (scopeRule.Property.ManagedType == ManagedDataType.YesNo)
		{
			if (scopeRule.Value == "0")
			{
				stringBuilder.Append("=FALSE");
			}
			else
			{
				stringBuilder.Append("=TRUE");
			}
		}
		else
		{
			stringBuilder.Append("='");
			stringBuilder.Append(ScopesManager.EncodeForUseAsQueryLiteral(scopeRule.Value));
			stringBuilder.Append("'");
		}
		keywordQuery.QueryProperties.Sid = WindowsIdentity.GetCurrent().User.ToString();
		keywordQuery.QueryProperties.QueryText = stringBuilder.ToString();
		keywordQuery.QueryProperties.ResultTypes = ResultType.RelevantResults;
		ResultTableCollection resultTableCollection = keywordQuery.Execute();
		return resultTableCollection[ResultType.RelevantResults].TotalRows;
	}

	internal override IEnumerable<string> GetContentSourceNames()
	{
		Content content = new Content(searchApplication);
		foreach (ContentSource cs in content.ContentSources)
		{
			yield return cs.Name;
		}
	}

	internal override IList<string> GetConsumerChanges(ref long lastChangeTimeStamp)
	{
		return scopesDatabase.GetChangedConsumers(ref lastChangeTimeStamp);
	}

	internal override ConsumerInfo GetConsumerInformation(string consumerName)
	{
		return scopesDatabase.GetConsumerInformation(consumerName);
	}
}
