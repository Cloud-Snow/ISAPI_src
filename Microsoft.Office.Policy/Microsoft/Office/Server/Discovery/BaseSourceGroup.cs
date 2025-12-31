using System;
using System.Collections.Generic;
using System.Globalization;
using System.IdentityModel.Claims;
using System.ServiceModel;
using System.Text;
using System.Threading;
using Microsoft.IdentityModel.Claims;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.Preservation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Discovery.Internal;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Discovery.Internal;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Discovery;

internal abstract class BaseSourceGroup
{
	private enum ChangeStatus
	{
		Added,
		Removed
	}

	protected bool m_preservationChanged;

	protected bool m_queryChanged;

	protected SPListItem m_sourceGroupItem;

	private static string queryOnHoldIdFormat;

	private Case m_parentCase;

	private Dictionary<int, ChangeStatus> m_changedSources = new Dictionary<int, ChangeStatus>();

	private List<Source> m_sourcesList;

	private Dictionary<int, Source> m_sourcesIndex;

	private SourceGroup m_parent;

	internal SourceGroup Parent => m_parent;

	internal Case ParentCase
	{
		get
		{
			if (m_parentCase == null)
			{
				m_parentCase = new Case(m_sourceGroupItem.Web);
			}
			return m_parentCase;
		}
	}

	internal Guid HoldId => new Guid(m_sourceGroupItem[DlcFieldIds.EDiscoveryHoldId] as string);

	internal string Name
	{
		get
		{
			return m_sourceGroupItem[DlcFieldIds.EDiscoveryName] as string;
		}
		set
		{
			m_sourceGroupItem[DlcFieldIds.EDiscoveryName] = value;
		}
	}

	internal IList<Source> Sources
	{
		get
		{
			EnsureSources();
			return m_sourcesList.AsReadOnly();
		}
	}

	internal SourceCollection Sources_Client => (SourceCollection)Sources;

	internal string Query
	{
		get
		{
			return m_sourceGroupItem[DlcFieldIds.EDiscoveryQuery] as string;
		}
		set
		{
			UpdateStringProperty(DlcFieldIds.EDiscoveryQuery, value);
		}
	}

	internal abstract List<PickerEntity> AuthorFilter { get; set; }

	internal abstract DateTime DateStartFilter { get; set; }

	internal abstract DateTime DateEndFilter { get; set; }

	internal virtual int ItemHoldPeriod
	{
		get
		{
			return 0;
		}
		set
		{
		}
	}

	internal virtual HoldPeriodType ItemHoldPeriodType
	{
		get
		{
			return HoldPeriodType.Day;
		}
		set
		{
		}
	}

	internal virtual HoldPeriodSourceColumn ItemHoldPeriodUseCreated
	{
		get
		{
			return HoldPeriodSourceColumn.Created;
		}
		set
		{
		}
	}

	internal abstract string DomainFilter { get; set; }

	internal string SPPropertiesFilter => DiscoveryHelper.BuildSPFilter(AuthorFilter, DateEndFilter, ParentCase.CaseWeb.Locale);

	internal string ExPropertiesFilter => DiscoveryHelper.BuildExFilter(AuthorFilter, DateStartFilter, DateEndFilter, DomainFilter, ParentCase.CaseWeb.Locale);

	internal bool Preserve
	{
		get
		{
			return (bool)m_sourceGroupItem[DlcFieldIds.EDiscoveryPreserve];
		}
		set
		{
			if (Preserve != value)
			{
				if (value && ParentCase.CaseClosed)
				{
					throw new DiscoveryException("Cannot preserve while case closed");
				}
				m_sourceGroupItem[DlcFieldIds.EDiscoveryPreserve] = value;
				m_preservationChanged = !m_preservationChanged;
			}
		}
	}

	internal double Items
	{
		get
		{
			if (m_sourceGroupItem[DlcFieldIds.EDiscoveryItems] != null)
			{
				return (double)m_sourceGroupItem[DlcFieldIds.EDiscoveryItems];
			}
			return 0.0;
		}
		set
		{
			m_sourceGroupItem[DlcFieldIds.EDiscoveryItems] = value;
		}
	}

	internal double Size
	{
		get
		{
			if (m_sourceGroupItem[DlcFieldIds.EDiscoverySize] != null)
			{
				return (double)m_sourceGroupItem[DlcFieldIds.EDiscoverySize];
			}
			return 0.0;
		}
		set
		{
			m_sourceGroupItem[DlcFieldIds.EDiscoverySize] = value;
		}
	}

	internal string CanonicalId => DiscoveryObjectFactory.CreateObjectId(Parent);

	internal bool BlockDelete
	{
		get
		{
			bool flag = false;
			if (Preserve)
			{
				flag = true;
				ULS.SendTraceTag(7946575u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "SourceGroup blocked from delete because Hold is still enabled, CasedId:{0}, HoldId: {1}", ParentCase.Id, HoldId);
			}
			else
			{
				flag = ContainsSourcesBlockingDelete();
			}
			ULS.SendTraceTag(7946576u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "SourceGroup blocked from delete status, CasedId:{0}, HoldId: {1}, BlockDelete: {2}", ParentCase.Id, HoldId, flag);
			return flag;
		}
	}

	internal int ItemId => m_sourceGroupItem.ID;

	internal SPListItem Item => m_sourceGroupItem;

	private static string QueryOnHoldIdFormat
	{
		get
		{
			if (string.IsNullOrWhiteSpace(queryOnHoldIdFormat))
			{
				StringBuilder stringBuilder = new StringBuilder("<View Scope=\"RecursiveAll\"><Query><Where><Eq><FieldRef ID=\"");
				stringBuilder.Append(DlcFieldIds.EDiscoveryHoldId);
				stringBuilder.Append("\"></FieldRef><Value Type=\"Guid\">{0}</Value></Eq></Where>");
				stringBuilder.Append(ContentIterator.ItemEnumerationOrderByIDDesc);
				stringBuilder.Append("</Query></View>");
				queryOnHoldIdFormat = stringBuilder.ToString();
			}
			return queryOnHoldIdFormat;
		}
	}

	internal BaseSourceGroup(SPListItem item, Case parentCase, SourceGroup parent)
	{
		m_preservationChanged = false;
		m_sourceGroupItem = item;
		m_parentCase = parentCase;
		m_parent = parent;
	}

	internal void Update()
	{
		ULS.SendTraceTag(4059918u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Beginning update of source group");
		List<DiscoveryAction> list = new List<DiscoveryAction>();
		Dictionary<Guid, KeyValuePair<SPListItem, KeyValuePair<Source, DiscoveryAction>>> dictionary = new Dictionary<Guid, KeyValuePair<SPListItem, KeyValuePair<Source, DiscoveryAction>>>();
		if (m_preservationChanged || m_queryChanged)
		{
			ULS.SendTraceTag(4059919u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Preservation changed");
			foreach (Source source3 in Sources)
			{
				if (source3.PreservationStatusTyped == DiscoveryStatus.CannotHold)
				{
					continue;
				}
				if (Preserve)
				{
					if (m_preservationChanged || !m_changedSources.ContainsKey(source3.ItemId))
					{
						source3.RevalidateSource(update: true, out var _);
						SPListItem item;
						DiscoveryAction discoveryAction = GetDiscoveryAction((!m_preservationChanged) ? DiscoveryActionType.UpdateHold : DiscoveryActionType.CreateHold, source3, out item);
						list.Add(discoveryAction);
						dictionary.Add(discoveryAction.ActionId, new KeyValuePair<SPListItem, KeyValuePair<Source, DiscoveryAction>>(item, new KeyValuePair<Source, DiscoveryAction>(source3, discoveryAction)));
					}
				}
				else if (m_preservationChanged && !m_changedSources.ContainsKey(source3.ItemId))
				{
					source3.RevalidateSource(update: true, out var _);
					SPListItem item2;
					DiscoveryAction discoveryAction2 = GetDiscoveryAction(DiscoveryActionType.ReleaseHold, source3, out item2);
					list.Add(discoveryAction2);
					dictionary.Add(discoveryAction2.ActionId, new KeyValuePair<SPListItem, KeyValuePair<Source, DiscoveryAction>>(item2, new KeyValuePair<Source, DiscoveryAction>(source3, discoveryAction2)));
				}
			}
		}
		if (m_preservationChanged ^ Preserve)
		{
			ULS.SendTraceTag(4059920u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Preservation changed XOR preserve");
			foreach (int key3 in m_changedSources.Keys)
			{
				Source source2;
				if (m_changedSources[key3] == ChangeStatus.Added)
				{
					if (Preserve && TryGetSourceById(key3, out var source) && source.PreservationStatusTyped != DiscoveryStatus.CannotHold)
					{
						SPListItem item3;
						DiscoveryAction discoveryAction3 = GetDiscoveryAction(DiscoveryActionType.CreateHold, source, out item3);
						list.Add(discoveryAction3);
						dictionary.Add(discoveryAction3.ActionId, new KeyValuePair<SPListItem, KeyValuePair<Source, DiscoveryAction>>(item3, new KeyValuePair<Source, DiscoveryAction>(source, discoveryAction3)));
					}
				}
				else if (ParentCase.TryGetSourceById(key3, out source2))
				{
					if (source2.PreservationStatusTyped != DiscoveryStatus.CannotHold)
					{
						SPListItem item4;
						DiscoveryAction discoveryAction4 = GetDiscoveryAction(DiscoveryActionType.ReleaseHold, source2, out item4);
						list.Add(discoveryAction4);
						dictionary.Add(discoveryAction4.ActionId, new KeyValuePair<SPListItem, KeyValuePair<Source, DiscoveryAction>>(item4, new KeyValuePair<Source, DiscoveryAction>(source2, discoveryAction4)));
					}
				}
				else
				{
					ULS.SendTraceTag(4059921u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Trying to remove preservation on source, but it didnt exist: Case {0}, Source {1}", ParentCase.Id.ToString(), key3.ToString(CultureInfo.InvariantCulture));
				}
			}
		}
		ParentCase.CaseStatistics.IgnoreWrite = true;
		if (list.Count > 0)
		{
			ULS.SendTraceTag(4059922u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Sending {0} actions to the discovery web service", list.Count);
			Dictionary<Guid, bool> dictionary2 = new Dictionary<Guid, bool>();
			SearchServiceApplicationProxy searchApplicationProxy = Microsoft.Office.DocumentManagement.CommonUtility.GetSearchApplicationProxy(m_sourceGroupItem.Web.Site);
			DiscoveryActionStatus[] array = null;
			if (searchApplicationProxy != null)
			{
				try
				{
					array = searchApplicationProxy.InvokeDiscoveryActions(ParentCase.DiscoveryConsole, list.ToArray());
				}
				catch (CommunicationException ex)
				{
					ULS.SendTraceTag(4059923u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Failed to connect to search service: {0}", ex.ToString());
				}
			}
			else
			{
				ULS.SendTraceTag(4059924u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Search Service Application proxy is null");
			}
			if (array != null)
			{
				ULS.SendTraceTag(4059925u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "{0} results returned from discovery web service", array.Length);
				DiscoveryActionStatus[] array2 = array;
				foreach (DiscoveryActionStatus discoveryActionStatus in array2)
				{
					ULS.SendTraceTag(7200777u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Updating status for ActionId:{0} CaseId: {1} Hold Id: {2} Status:{3} Error:{4}", discoveryActionStatus.ActionId, discoveryActionStatus.CaseId, discoveryActionStatus.HoldId, discoveryActionStatus.Status, discoveryActionStatus.ErrorMessage);
					SPListItem key = dictionary[discoveryActionStatus.ActionId].Key;
					key[DlcFieldIds.EDiscoveryPreservationStatus] = (int)discoveryActionStatus.Status;
					key.Update();
					dictionary[discoveryActionStatus.ActionId].Value.Key.UpdateLogAndPreservationStatus(Parent, dictionary[discoveryActionStatus.ActionId].Value.Value.ActionType, discoveryActionStatus.Status, discoveryActionStatus.ErrorMessage);
					dictionary2[discoveryActionStatus.ActionId] = true;
				}
			}
			else
			{
				ULS.SendTraceTag(4059926u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "InvokeDiscoveryActions returned null");
			}
			foreach (DiscoveryAction item5 in list)
			{
				if (!dictionary2.ContainsKey(item5.ActionId))
				{
					ULS.SendTraceTag(4059927u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Unhandled action found");
					SPListItem key2 = dictionary[item5.ActionId].Key;
					key2[DlcFieldIds.EDiscoveryPreservationStatus] = 7;
					key2.Update();
					dictionary[item5.ActionId].Value.Key.UpdateLogAndPreservationStatus(Parent, dictionary[item5.ActionId].Value.Value.ActionType, DiscoveryStatus.Failed, string.Empty);
				}
			}
			ParentCase.CaseStatistics.IgnoreWrite = false;
			ParentCase.CaseStatistics.WriteStatistics();
		}
		bool flag = m_sourceGroupItem.ID == 0;
		m_sourceGroupItem.Update();
		m_changedSources.Clear();
		m_preservationChanged = false;
		if (flag)
		{
			Parent.SourceGroupCreated();
		}
		ULS.SendTraceTag(4059928u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Ending update of source group");
	}

	internal void Delete()
	{
		if (BlockDelete)
		{
			throw new DiscoveryException("Cannot delete if BlockDelete is true");
		}
		m_sourceGroupItem.Delete();
		Parent.SourceGroupDeleted();
	}

	internal void AddSource(Source sourceToAdd)
	{
		if (sourceToAdd == null)
		{
			throw new ArgumentNullException("sourceToAdd");
		}
		SPFieldLookupValueCollection sPFieldLookupValueCollection = GetSourceLookupTyped();
		if (sPFieldLookupValueCollection != null)
		{
			if (sPFieldLookupValueCollection.ContainsId(sourceToAdd.ItemId))
			{
				return;
			}
		}
		else
		{
			sPFieldLookupValueCollection = new SPFieldLookupValueCollection();
		}
		SPFieldLookupValue item = new SPFieldLookupValue(sourceToAdd.ItemId, string.Empty);
		sPFieldLookupValueCollection.Add(item);
		m_sourceGroupItem[DlcFieldIds.EDiscoverySourceLookup] = sPFieldLookupValueCollection;
		if (m_changedSources.ContainsKey(sourceToAdd.ItemId))
		{
			m_changedSources.Remove(sourceToAdd.ItemId);
		}
		else
		{
			m_changedSources.Add(sourceToAdd.ItemId, ChangeStatus.Added);
		}
		m_sourcesList = null;
	}

	internal void RemoveSource(Source sourceToRemove)
	{
		if (sourceToRemove == null)
		{
			throw new ArgumentNullException("sourceToRemove");
		}
		SPFieldLookupValue sPFieldLookupValue = null;
		SPFieldLookupValueCollection sourceLookupTyped = GetSourceLookupTyped();
		if (sourceLookupTyped != null)
		{
			foreach (SPFieldLookupValue item in sourceLookupTyped)
			{
				if (item.LookupId == sourceToRemove.ItemId)
				{
					sPFieldLookupValue = item;
					break;
				}
			}
		}
		if (sPFieldLookupValue != null)
		{
			sourceLookupTyped.Remove(sPFieldLookupValue);
			m_sourceGroupItem[DlcFieldIds.EDiscoverySourceLookup] = sourceLookupTyped;
			if (m_changedSources.ContainsKey(sourceToRemove.ItemId))
			{
				m_changedSources.Remove(sourceToRemove.ItemId);
			}
			else
			{
				m_changedSources.Add(sourceToRemove.ItemId, ChangeStatus.Removed);
			}
			m_sourcesList = null;
			return;
		}
		throw new ArgumentOutOfRangeException("sourceToRemove");
	}

	internal void ClearSources()
	{
		SPFieldLookupValueCollection sourceLookupTyped = GetSourceLookupTyped();
		if (sourceLookupTyped != null)
		{
			foreach (SPFieldLookupValue item in sourceLookupTyped)
			{
				if (m_changedSources.ContainsKey(item.LookupId))
				{
					m_changedSources.Remove(item.LookupId);
				}
				else
				{
					m_changedSources.Add(item.LookupId, ChangeStatus.Removed);
				}
			}
		}
		m_sourceGroupItem[DlcFieldIds.EDiscoverySourceLookup] = new SPFieldLookupValueCollection();
		m_sourcesList = null;
	}

	private void EnsureSources()
	{
		if (m_sourcesList != null)
		{
			return;
		}
		m_sourcesList = new List<Source>();
		m_sourcesIndex = new Dictionary<int, Source>();
		SPFieldLookupValueCollection sourceLookupTyped = GetSourceLookupTyped();
		if (sourceLookupTyped == null)
		{
			return;
		}
		foreach (SPFieldLookupValue item in sourceLookupTyped)
		{
			if (ParentCase.TryGetSourceById(item.LookupId, out var source))
			{
				m_sourcesList.Add(source);
				m_sourcesIndex[source.ItemId] = source;
				continue;
			}
			ULS.SendTraceTag(4059929u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Sourcegroup has source that no longer exists: Case {0}, Sourcegroup {1}, Source {2}", ParentCase.Id.ToString(), HoldId.ToString(), item.LookupId.ToString(CultureInfo.InvariantCulture));
		}
	}

	internal string GetQuery(Source source)
	{
		Sources sources = new Sources();
		SourceInfo sourceInfo = new SourceInfo();
		sourceInfo.SourceId = source.ContainerId;
		sourceInfo.SourceFederationId = source.FederationId.ToString();
		sourceInfo.SourceGroupKeywordQuery = Query;
		sourceInfo.SourceGroupId = string.Empty;
		if (source.IsLocation)
		{
			sources.SourceType = SourceTypes.SharePoint;
			sourceInfo.SourceGroupProperties = SPPropertiesFilter;
			sources.AddSource(sourceInfo);
		}
		else
		{
			sources.SourceType = SourceTypes.Exchange;
			sourceInfo.SourceGroupProperties = ExPropertiesFilter;
			sources.AddSource(sourceInfo);
		}
		DiscoverySearchKQLQueryBuilder discoverySearchKQLQueryBuilder = new DiscoverySearchKQLQueryBuilder(null, null, null, sources.ToXml());
		if (source.IsLocation)
		{
			return discoverySearchKQLQueryBuilder.GetDiscoverySearchKQLQuery(excludePathRestriction: true);
		}
		Dictionary<string, List<DiscoverySearchExchangeQuery>> discoverySearchExchangeKQLQuery = discoverySearchKQLQueryBuilder.GetDiscoverySearchExchangeKQLQuery(includeSearchAllOnEmptyQuery: true);
		foreach (string key in discoverySearchExchangeKQLQuery.Keys)
		{
			if (discoverySearchExchangeKQLQuery[key].Count > 0)
			{
				return discoverySearchExchangeKQLQuery[key][0].Query;
			}
		}
		return string.Empty;
	}

	internal DiscoveryAction GetDiscoveryAction(DiscoveryActionType actionType, Source source, out SPListItem item)
	{
		DiscoveryAction discoveryAction = new DiscoveryAction();
		discoveryAction.ActionId = Guid.NewGuid();
		discoveryAction.ActionType = actionType;
		discoveryAction.CaseId = ParentCase.Id;
		discoveryAction.DiscoveryConsoleId = ParentCase.ConsoleId;
		discoveryAction.Query = GetQuery(source);
		discoveryAction.HoldId = HoldId;
		discoveryAction.PropertyBag["Locale"] = ParentCase.CaseWeb.Locale.LCID.ToString(CultureInfo.InvariantCulture);
		discoveryAction.PropertyBag["Language"] = ParentCase.CaseWeb.Language.ToString(CultureInfo.InvariantCulture);
		discoveryAction.PropertyBag["ItemHoldPeriod"] = ItemHoldPeriod.ToString(CultureInfo.InvariantCulture);
		discoveryAction.PropertyBag["ItemHoldPeriodType"] = ItemHoldPeriodType.ToString();
		discoveryAction.PropertyBag["ItemHoldPeriodUseCreated"] = ItemHoldPeriodUseCreated.ToString();
		if (source.IsMailbox)
		{
			discoveryAction.ContainerId = source.ContainerId;
			discoveryAction.FederationId = source.FederationId;
			discoveryAction.ExternalFederationId = source.ExternalFederationId;
			string upn = GetUpn();
			if (!string.IsNullOrEmpty(upn))
			{
				discoveryAction.PropertyBag.Add(DiscoveryFederationConstants.InitiatorUpn, upn);
			}
			if (SPContext.Current != null && SPContext.Current.Web != null)
			{
				discoveryAction.PropertyBag.Add(DiscoveryFederationConstants.InitiatorEmail, SPContext.Current.Web.CurrentUser.Email);
			}
			discoveryAction.PropertyBag.Add(DiscoveryFederationConstants.TargetSmtpAddress, source.DisplayId);
			ExchangeSettings exchangeSettings = ExchangeUtility.GetExchangeSettings(GetSiteSubscriptionId(ParentCase.CaseWeb.Site), ParentCase.CaseWeb.Site.WebApplication, "EDiscovery", source.DisplayId);
			Dictionary<string, string> propertyBag = exchangeSettings.GetPropertyBag();
			foreach (string key in propertyBag.Keys)
			{
				discoveryAction.PropertyBag[key] = propertyBag[key];
			}
		}
		else
		{
			discoveryAction.WebId = source.WebId;
			discoveryAction.FederationId = source.FederationId;
			discoveryAction.ContainerId = source.ContainerId;
		}
		item = ParentCase.SourceInstanceList.AddItem();
		item[DlcFieldIds.EDiscoveryActionId] = discoveryAction.ActionId;
		item[DlcFieldIds.EDiscoveryActionType] = (int)discoveryAction.ActionType;
		item[DlcFieldIds.EDiscoveryHoldId] = HoldId;
		item[DlcFieldIds.EDiscoverySourceId] = source.ItemId;
		item[DlcFieldIds.EDiscoveryPreservationFiltered] = !string.IsNullOrEmpty(Query);
		return discoveryAction;
	}

	private static Guid GetSiteSubscriptionId(SPSite site)
	{
		Guid result = Guid.Empty;
		if (site.SiteSubscription != null)
		{
			result = site.SiteSubscription.Id.Id;
		}
		return result;
	}

	private static string GetUpn()
	{
		if (!(Thread.CurrentPrincipal.Identity is IClaimsIdentity { IsAuthenticated: not false } claimsIdentity))
		{
			return null;
		}
		foreach (Microsoft.IdentityModel.Claims.Claim claim in claimsIdentity.Claims)
		{
			if (SPClaimTypes.Equals(System.IdentityModel.Claims.ClaimTypes.Upn, claim.ClaimType))
			{
				return claim.Value;
			}
		}
		return null;
	}

	private SPFieldLookupValueCollection GetSourceLookupTyped()
	{
		SPFieldLookupValueCollection sPFieldLookupValueCollection = m_sourceGroupItem[DlcFieldIds.EDiscoverySourceLookup] as SPFieldLookupValueCollection;
		if (sPFieldLookupValueCollection == null)
		{
			string text = m_sourceGroupItem[DlcFieldIds.EDiscoverySourceLookup] as string;
			sPFieldLookupValueCollection = (string.IsNullOrEmpty(text) ? new SPFieldLookupValueCollection() : new SPFieldLookupValueCollection(text));
		}
		return sPFieldLookupValueCollection;
	}

	protected void UpdateNumberProperty(Guid propertyId, int propertyValue)
	{
		if ((m_sourceGroupItem[propertyId] != null && propertyValue != (int)m_sourceGroupItem[propertyId]) || (m_sourceGroupItem[propertyId] != null && propertyValue != 0))
		{
			m_queryChanged = true;
		}
		m_sourceGroupItem[propertyId] = propertyValue;
	}

	protected void UpdateStringProperty(Guid propertyId, string propertyValue)
	{
		if (propertyValue != (string)m_sourceGroupItem[propertyId] && (m_sourceGroupItem[propertyId] != null || !string.IsNullOrEmpty(propertyValue)))
		{
			m_queryChanged = true;
		}
		m_sourceGroupItem[propertyId] = propertyValue;
	}

	protected void UpdateDateProperty(Guid propertyId, DateTime propertyValue, out bool emptyDate)
	{
		bool flag = false;
		emptyDate = false;
		if (m_sourceGroupItem[propertyId] != null)
		{
			DateTime dateTime = (DateTime)m_sourceGroupItem[propertyId];
			if (dateTime != propertyValue)
			{
				flag = true;
			}
		}
		else if (propertyValue != DateTime.MinValue)
		{
			flag = true;
		}
		if (flag)
		{
			m_queryChanged = true;
			if (propertyValue == DateTime.MinValue)
			{
				m_sourceGroupItem[propertyId] = null;
				emptyDate = true;
			}
			else
			{
				m_sourceGroupItem[propertyId] = propertyValue;
			}
		}
	}

	internal bool ContainsSourceId(int id)
	{
		EnsureSources();
		return m_sourcesIndex.ContainsKey(id);
	}

	internal bool TryGetSourceById(int id, out Source source)
	{
		EnsureSources();
		return m_sourcesIndex.TryGetValue(id, out source);
	}

	private bool ContainsSourcesBlockingDelete()
	{
		bool blockDelete = false;
		HashSet<int> processedSources = new HashSet<int>();
		SPQuery sPQuery = new SPQuery();
		sPQuery.ViewXml = string.Format(CultureInfo.InvariantCulture, QueryOnHoldIdFormat, new object[1] { HoldId });
		ContentIterator ci = new ContentIterator();
		ci.ProcessListItems(ParentCase.SourceInstanceList, sPQuery, delegate(SPListItem discoveryActionItem)
		{
			int num = (int)discoveryActionItem[DlcFieldIds.EDiscoverySourceId];
			if (!processedSources.Contains(num) && ParentCase.TryGetSourceById(num, out var _))
			{
				processedSources.Add(num);
				if (Enum.TryParse<DiscoveryStatus>(discoveryActionItem[DlcFieldIds.EDiscoveryPreservationStatus] as string, out var result) && (result == DiscoveryStatus.Pending || result == DiscoveryStatus.InProgress || result == DiscoveryStatus.OnFilteredHold || result == DiscoveryStatus.OnHold || result == DiscoveryStatus.PartiallyOnHold || result == DiscoveryStatus.Failed || result == DiscoveryStatus.TimedOut))
				{
					ULS.SendTraceTag(7946577u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "SourceGroup blocked from delete because of the latest discovery action status, CaseId:{0}, HoldId: {1}, SourceId: {2}, DiscoveryActionId: {3}, Status: {4}", ParentCase.Id, HoldId, num, discoveryActionItem[DlcFieldIds.EDiscoveryActionId], result);
					blockDelete = true;
					ci.Cancel = true;
				}
			}
		}, null);
		return blockDelete;
	}
}
