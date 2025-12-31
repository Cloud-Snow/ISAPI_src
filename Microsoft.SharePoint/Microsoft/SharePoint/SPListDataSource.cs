using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Security.Principal;
using System.ServiceModel;
using System.Text;
using System.Threading;
using System.Xml;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.MetadataModel.Static;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint;

/// <summary>Provides information about an external data list.</summary>
[ClientCallableType(Name = "ListDataSource", ServerTypeId = "{06bfe4a5-1516-4b55-a6d7-ecbe3ff7a3c8}", ValueObject = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPListDataSource
{
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public static class BDCProperties
	{
		public const string MetadataCatalogFileName = "MetadataCatalogFileName";

		public const string LobSystemInstance = "LobSystemInstance";

		public const string EntityNamespace = "EntityNamespace";

		public const string Entity = "Entity";

		public const string SpecificFinder = "SpecificFinder";
	}

	internal delegate bool CompareDelegate(string verb, object lValue, object rvalue);

	private const uint c_cmsMaximumExpectedExecutionTime = 60000u;

	private static readonly DateTime DateMinSuported = new DateTime(1900, 1, 1);

	private static readonly DateTime DateMaxSupported = new DateTime(8900, 12, 31);

	private static Dictionary<string, bool> s_dictpropWhiteList;

	private SPList m_listParent;

	private Dictionary<string, string> m_dictprop;

	private uint m_entid;

	private IEntity m_entity;

	private bool m_fEntityOffline;

	private bool m_fCapabilitiesDetermined;

	private bool m_fSupportsCreate;

	private bool m_fSupportsRead;

	private bool m_fSupportsUpdate;

	private bool m_fSupportsDelete;

	private bool m_fSupportsQuery;

	private bool m_fHasCreator;

	private bool m_fHasUpdater;

	private bool m_fHasSubscriber;

	private bool m_fHasUnsubscriber;

	private IMethodInstance m_mthdinstCreator;

	private IMethodInstance m_mthdinstUpdater;

	private IView m_viewCreator;

	private IView m_viewUpdater;

	[ClientCallable(Name = "Properties")]
	[ClientCallableConstraint(FixedId = "a", Type = ClientCallableConstraintType.Custom, Value = "It MUST have LobSystemInstance, EntityNamespace, Entity and SpecificFinder properties and their values.")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	internal Dictionary<string, string> Properties_Client => m_dictprop;

	internal static Dictionary<string, bool> PropertyWhiteList
	{
		get
		{
			EnsurePropertyWhiteListDict();
			return s_dictpropWhiteList;
		}
	}

	internal string MetadataCatalogFileName
	{
		get
		{
			if (!UsesFileBackedMetadataCatalog)
			{
				return null;
			}
			return m_dictprop["MetadataCatalogFileName"];
		}
	}

	internal bool UsesFileBackedMetadataCatalog => m_dictprop.ContainsKey("MetadataCatalogFileName");

	internal string LobSystemInstanceName => m_dictprop["LobSystemInstance"];

	internal string EntityNamespace => m_dictprop["EntityNamespace"];

	internal string EntityName => m_dictprop["Entity"];

	internal string SpecificFinderName => m_dictprop["SpecificFinder"];

	internal ILobSystem LobSystem => Entity.GetLobSystem();

	internal ILobSystemInstance LobSystemInstance
	{
		get
		{
			INamedLobSystemInstanceDictionary lobSystemInstances = LobSystem.GetLobSystemInstances();
			return lobSystemInstances[LobSystemInstanceName];
		}
	}

	internal IEntity Entity
	{
		get
		{
			if (m_entity == null)
			{
				if (m_fEntityOffline)
				{
					ULS.SendTraceTag(1719154022u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "External List: Failed to find external content type '{0}' in entity namespace '{1}' for list at URL '{2}'.", EntityName, EntityNamespace, ParentList.RootFolderUrl);
					string strMessage = SPResource.GetString("ExternalDataLists_EntityNotAvailable", EntityNamespace, EntityName);
					throw new SPException(strMessage);
				}
				if (ParentList != null)
				{
					m_entity = GetEntity(ParentList.ParentWeb);
				}
			}
			return m_entity;
		}
	}

	internal uint EntityId
	{
		get
		{
			return m_entid;
		}
		set
		{
			if (m_entid != value)
			{
				m_entid = value;
				m_entity = null;
			}
		}
	}

	internal int ItemCount
	{
		get
		{
			string bdcidFirstRow = string.Empty;
			string bdcidNextPageRow = string.Empty;
			GetFilteredEntityInstances(null, fFormatDates: false, fUTCToLocal: true, null, 1, fBackwardsPaging: false, ref bdcidFirstRow, ref bdcidNextPageRow, out var _, out var _, out var mapRowOrdering, out var _);
			return mapRowOrdering.Count;
		}
	}

	internal bool SupportsCreate
	{
		get
		{
			if (!m_fCapabilitiesDetermined)
			{
				DetermineViewGroupCapabilities();
			}
			return m_fSupportsCreate;
		}
	}

	internal bool SupportsRead
	{
		get
		{
			if (!m_fCapabilitiesDetermined)
			{
				DetermineViewGroupCapabilities();
			}
			return m_fSupportsRead;
		}
	}

	internal bool SupportsUpdate
	{
		get
		{
			if (!m_fCapabilitiesDetermined)
			{
				DetermineViewGroupCapabilities();
			}
			return m_fSupportsUpdate;
		}
	}

	internal bool SupportsDelete
	{
		get
		{
			if (!m_fCapabilitiesDetermined)
			{
				DetermineViewGroupCapabilities();
			}
			return m_fSupportsDelete;
		}
	}

	internal bool SupportsQuery
	{
		get
		{
			if (!m_fCapabilitiesDetermined)
			{
				DetermineViewGroupCapabilities();
			}
			return m_fSupportsQuery;
		}
	}

	internal bool SupportEvents
	{
		get
		{
			if (!m_fCapabilitiesDetermined)
			{
				DetermineViewGroupCapabilities();
			}
			if (m_fHasSubscriber)
			{
				return m_fHasUnsubscriber;
			}
			return false;
		}
	}

	internal bool HasCreator
	{
		get
		{
			if (!m_fCapabilitiesDetermined)
			{
				DetermineViewGroupCapabilities();
			}
			return m_fHasCreator;
		}
	}

	internal bool HasUpdater
	{
		get
		{
			if (!m_fCapabilitiesDetermined)
			{
				DetermineViewGroupCapabilities();
			}
			return m_fHasUpdater;
		}
	}

	internal int FieldCount
	{
		get
		{
			IFieldCollection fieldCollectionFromEntity = GetFieldCollectionFromEntity();
			return fieldCollectionFromEntity.Count + 1;
		}
	}

	private static string ValidKeys
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder(256);
			stringBuilder.Append("{ \"");
			stringBuilder.Append("LobSystemInstance");
			stringBuilder.Append("\", \"");
			stringBuilder.Append("EntityNamespace");
			stringBuilder.Append("\", \"");
			stringBuilder.Append("Entity");
			stringBuilder.Append("\", \"");
			stringBuilder.Append("SpecificFinder");
			stringBuilder.Append("\" }");
			return stringBuilder.ToString();
		}
	}

	internal SPList ParentList
	{
		get
		{
			return m_listParent;
		}
		set
		{
			m_listParent = value;
		}
	}

	internal IView CreatorView
	{
		get
		{
			if (!m_fCapabilitiesDetermined)
			{
				DetermineViewGroupCapabilities();
			}
			return m_viewCreator;
		}
	}

	internal IView UpdaterView
	{
		get
		{
			if (!m_fCapabilitiesDetermined)
			{
				DetermineViewGroupCapabilities();
			}
			return m_viewUpdater;
		}
	}

	public SPListDataSource()
	{
		m_dictprop = new Dictionary<string, string>();
	}

	internal SPListDataSource(SPList listParent, string xml)
	{
		m_dictprop = new Dictionary<string, string>();
		FromXml(xml);
		m_listParent = listParent;
	}

	internal IEntity GetEntity(SPWeb webContext)
	{
		if (m_entity == null)
		{
			if (m_entid == 0 || UsesFileBackedMetadataCatalog)
			{
				InitializeByEntityNameAndNamespace(webContext);
			}
			else
			{
				InitializeByEntityId(webContext);
			}
		}
		return m_entity;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public IEntity GetEntity()
	{
		return GetEntity(ParentList.ParentWeb);
	}

	/// <summary>Returns the value of a property about the external data source.</summary>
	/// <returns>The value of the property.<see cref="T:System.String" />.</returns>
	/// <param name="key">The name of the property to return.</param>
	public string GetProperty(string key)
	{
		string value = null;
		if (!m_dictprop.TryGetValue(key, out value))
		{
			StackTrace stackTrace = new StackTrace(fNeedFileInfo: true);
			ULS.SendTraceTag(943140971u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "External List: No '{0}' property in the SPListDataSource, must be one of {1}. Stack trace: {2}", key, ValidKeys, stackTrace.ToString());
		}
		return value;
	}

	/// <param name="key"></param>
	/// <param name="value"></param>
	public void SetProperty(string key, string value)
	{
		if (!PropertyWhiteList.ContainsKey(key))
		{
			throw new ArgumentException(SPResource.GetString("SPListDataSource_InvalidProperty", key));
		}
		m_dictprop.Add(key, value);
	}

	private IMetadataCatalog GetMetadataCatalog(SPWeb webContext)
	{
		IMetadataCatalog metadataCatalog = null;
		if (webContext == null)
		{
			throw new ArgumentException("webContext");
		}
		if (webContext == null && ParentList != null)
		{
			webContext = ParentList.ParentWeb;
		}
		try
		{
			metadataCatalog = ((webContext == null) ? BdcClientUtil.MetadataCatalog : ((!UsesFileBackedMetadataCatalog) ? BdcClientUtil.GetMetadataCatalog(webContext.Site) : BdcClientUtil.GetFileBackedMetadataCatalog(webContext, SPUrlUtility.CombineUrl("BusinessDataMetadataCatalog", MetadataCatalogFileName))));
		}
		catch (InvalidOperationException ex)
		{
			ULS.SendTraceTag(1700949042u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "External List: Failed to determine an appropriate BDC service for the site collection at URL '{0}'. Exception: {1}", (webContext != null) ? webContext.Site.Url : "(unknown)", ex.ToString());
			string text = SPResource.GetString("ExternalDataLists_MetadataCatalogNotAvailable", (webContext != null) ? webContext.Site.Url : string.Empty);
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, text);
			throw new SPException(text, ex);
		}
		catch (HybridSsoAuthenticationException ex2)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, ex2.Message);
			if (ex2.CredentialEntryUrl != null)
			{
				throw new NeedHybridSsoCredentialsException(ex2.CredentialEntryUrl.AbsoluteUri);
			}
			throw new SPException(ex2.Message, ex2);
		}
		catch (AuthenticationException ex3)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, ex3.Message);
			if (ex3.CredentialEntryUrl != null)
			{
				throw new NeedSsoCredentialsException(BdcClientUtil.GetFullCredentialsUrl(ex3));
			}
			throw new SPException(ex3.Message, ex3);
		}
		catch (AccessDeniedException ex4)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, ex4.Message);
			throw new SPException(ex4.Message, ex4);
		}
		catch (RuntimeException ex5)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, ex5.Message);
			throw new SPException(ex5.Message, ex5);
		}
		catch (CommunicationException innerEx)
		{
			string text2 = SPResource.GetString("BDC_ServiceInternalError");
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, text2);
			throw new SPException(text2, innerEx);
		}
		catch (Exception ex6)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, ex6.Message);
			throw;
		}
		if (metadataCatalog == null)
		{
			string text3 = SPResource.GetString("ExternalDataLists_MetadataCatalogNotAvailable", (webContext != null) ? webContext.Site.Url : string.Empty);
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, text3);
			throw new SPException(text3);
		}
		return metadataCatalog;
	}

	private void InitializeByEntityNameAndNamespace(SPWeb webContext)
	{
		try
		{
			IMetadataCatalog metadataCatalog = GetMetadataCatalog(webContext);
			m_entid = (uint)(m_entity = metadataCatalog.GetEntity(EntityNamespace, EntityName)).Id;
			m_fEntityOffline = false;
		}
		catch (MetadataObjectNotFoundException ex)
		{
			ULS.SendTraceTag(1651600177u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "External List: Lookup of entity namespace '{0}', name '{1}' failed. Exception: {2}", EntityNamespace, EntityName, ex.ToString());
			string text = SPResource.GetString("ExternalDataLists_EntityNotAvailable", EntityNamespace, EntityName);
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, text);
			throw new SPException(text, ex);
		}
		catch (HybridSsoAuthenticationException ex2)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, ex2.Message);
			if (ex2.CredentialEntryUrl != null)
			{
				throw new NeedHybridSsoCredentialsException(ex2.CredentialEntryUrl.AbsoluteUri);
			}
			throw new SPException(ex2.Message, ex2);
		}
		catch (AuthenticationException ex3)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, ex3.Message);
			if (ex3.CredentialEntryUrl != null)
			{
				throw new NeedSsoCredentialsException(BdcClientUtil.GetFullCredentialsUrl(ex3));
			}
			throw new SPException(ex3.Message, ex3);
		}
		catch (AccessDeniedException ex4)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, ex4.Message);
			throw new SPException(ex4.Message, ex4);
		}
		catch (RuntimeException ex5)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, ex5.Message);
			throw new SPException(ex5.Message, ex5);
		}
		catch (CommunicationException innerEx)
		{
			string text2 = SPResource.GetString("BDC_ServiceInternalError");
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, text2);
			throw new SPException(text2, innerEx);
		}
	}

	private void InitializeByEntityId(SPWeb webContext)
	{
		if (m_fEntityOffline)
		{
			ULS.SendTraceTag(1719154023u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "External List: Failed to find external content type '{0}' in entity namespace '{1}' for list at URL '{2}'.", EntityName, EntityNamespace, ParentList.RootFolderUrl);
			string strMessage = SPResource.GetString("ExternalDataLists_EntityNotAvailable", EntityNamespace, EntityName);
			throw new SPException(strMessage);
		}
		DatabaseBackedMetadataCatalog databaseBackedMetadataCatalog = GetMetadataCatalog(webContext) as DatabaseBackedMetadataCatalog;
		try
		{
			m_entity = databaseBackedMetadataCatalog.GetById(m_entid, typeof(Microsoft.SharePoint.BusinessData.MetadataModel.Static.Entity)) as IEntity;
			m_fEntityOffline = false;
		}
		catch (MetadataObjectNotFoundException ex)
		{
			ULS.SendTraceTag(963929722u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "External List: Lookup of Entity by Id failed for Id '{0}'.  Reverting to lookup by entity name '{1}' and namespace '{2}'.Exception: {3}", m_entid, EntityName, EntityNamespace, ex.ToString());
			uint entid = m_entid;
			InitializeByEntityNameAndNamespace(webContext);
			ULS.SendTraceTag(963929904u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "External List: Old EntityId was '{0}', new EntityId is '{1}'.", entid, m_entid);
			if (m_listParent != null)
			{
				SPExternalList.UpdateEntityIdForList(m_listParent, m_entid);
			}
		}
		catch (HybridSsoAuthenticationException ex2)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, ex2.Message);
			if (ex2.CredentialEntryUrl != null)
			{
				throw new NeedHybridSsoCredentialsException(ex2.CredentialEntryUrl.AbsoluteUri);
			}
			throw new SPException(ex2.Message, ex2);
		}
		catch (AuthenticationException ex3)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, ex3.Message);
			if (ex3.CredentialEntryUrl != null)
			{
				throw new NeedSsoCredentialsException(BdcClientUtil.GetFullCredentialsUrl(ex3));
			}
			throw new SPException(ex3.Message, ex3);
		}
		catch (AccessDeniedException ex4)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, ex4.Message);
			throw new SPException(ex4.Message, ex4);
		}
		catch (RuntimeException ex5)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, ex5.Message);
			throw new SPException(ex5.Message, ex5);
		}
		catch (CommunicationException innerEx)
		{
			string text = SPResource.GetString("BDC_ServiceInternalError");
			BdcClientUtil.LogBcsErrorToUsageProvider(webContext, text);
			throw new SPException(text, innerEx);
		}
	}

	internal bool SpecifiesExcludeFromOfflineClient()
	{
		bool result = false;
		IEntity entity = Entity;
		object value = null;
		if (entity.GetProperties().TryGetValue("ExcludeFromOfflineClientForList", out value))
		{
			bool result2 = false;
			if (bool.TryParse(value.ToString(), out result2))
			{
				result = result2;
			}
		}
		return result;
	}

	internal bool UsesLegacyWebServiceShim()
	{
		ILobSystem lobSystem = LobSystem;
		if (lobSystem.SystemType == SystemType.WebService)
		{
			return true;
		}
		return false;
	}

	internal void GetFilteredEntityInstances(XmlDocument xdQueryView, bool fFormatDates, bool fUTCToLocal, string firstRowId, int firstRowIndex, bool fBackwardsPaging, ref string bdcidFirstRow, ref string bdcidNextPageRow, out List<string> lstColumnNames, out Dictionary<string, int> dictColumnsUsed, out List<int> mapRowOrdering, out List<object[]> lstEntityData)
	{
		CheckUserIsAuthorized(SPBasePermissions.ViewListItems);
		string text = string.Format(CultureInfo.InvariantCulture, "SPListDataSource.GetFilteredEntityInstances: EntityNamespace '{0}' Entity '{1}'.", new object[2] { EntityNamespace, EntityName });
		ULS.SendTraceTag(1651600178u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, text);
		using (new SPMonitoredScope(text, 60000u, new SPSqlQueryCounter(0), new SPRequestUsageCounter(0)))
		{
			GetFilteredEntityInstancesInternal(xdQueryView, fFormatDates, fUTCToLocal, firstRowId, firstRowIndex, fBackwardsPaging, ref bdcidFirstRow, ref bdcidNextPageRow, out lstColumnNames, out dictColumnsUsed, out mapRowOrdering, out lstEntityData);
		}
	}

	private void GetFilteredEntityInstancesInternal(XmlDocument xdQueryView, bool fFormatDates, bool fUTCToLocal, string firstRowId, int firstRowIndex, bool fBackwardsPaging, ref string bdcidFirstRow, ref string bdcidNextPageRow, out List<string> lstColumnNames, out Dictionary<string, int> dictColumnsUsed, out List<int> mapRowOrdering, out List<object[]> lstEntityData)
	{
		bdcidFirstRow = string.Empty;
		bdcidNextPageRow = string.Empty;
		lstColumnNames = new List<string>();
		dictColumnsUsed = new Dictionary<string, int>();
		mapRowOrdering = new List<int>();
		Dictionary<string, SPFieldType> dictionary = new Dictionary<string, SPFieldType>();
		lstEntityData = new List<object[]>();
		ChangeCAMLFiltersToDataSourceFilters(xdQueryView);
		CreateDataSourceSortFilterIfPossible(xdQueryView);
		XmlNode xnMethodAndFilters = xdQueryView.SelectSingleNode("/View/Method");
		XmlNodeList xmlNodeList = xdQueryView.SelectNodes("//FieldRef/@Name");
		int num = 0;
		try
		{
			foreach (XmlNode item in xmlNodeList)
			{
				if (!dictColumnsUsed.ContainsKey(item.Value) && item.Value != "BdcIdentity" && !item.Value.StartsWith("bdil", StringComparison.Ordinal))
				{
					lstColumnNames.Add(item.Value);
					dictColumnsUsed[item.Value] = num;
					dictionary[item.Value] = ParentList.Fields.GetFieldByInternalName(item.Value).Type;
					num++;
				}
			}
		}
		catch (ArgumentException ex)
		{
			throw new SPException(ex.Message);
		}
		lstColumnNames.Add("BdcIdentity");
		dictColumnsUsed["BdcIdentity"] = num;
		CAMLSortFilter.OperatorObject obj = CAMLSortFilter.BuildFilterTree(xdQueryView, ParentList);
		XmlNode xmlNode2 = xdQueryView.SelectSingleNode("/View/RowLimit");
		int result = int.MaxValue;
		if (xmlNode2 != null && (!int.TryParse(xmlNode2.InnerText, out result) || result == 0))
		{
			result = int.MaxValue;
		}
		IEntityInstanceEnumerator entityInstanceEnumerator = null;
		int count = lstColumnNames.Count;
		try
		{
			entityInstanceEnumerator = GetEntityInstanceEnumerator(xnMethodAndFilters);
			while (entityInstanceEnumerator.MoveNext())
			{
				IEntityInstance current = entityInstanceEnumerator.Current;
				object[] array = new object[count];
				num = 0;
				foreach (string lstColumnName in lstColumnNames)
				{
					if (lstColumnName == "BdcIdentity")
					{
						array[num] = SPExternalList.GetBdcIdentityFromEntityInstance(current);
						continue;
					}
					string unescaped = SPExternalList.ComputeBdcFieldNameFromSPFieldName(ParentList.ParentWeb, lstColumnName);
					try
					{
						string fieldDotNotation = Microsoft.BusinessData.Infrastructure.Util.EscapeDotNotationPath(unescaped);
						object inputVal = current[fieldDotNotation];
						SPFieldType fieldType = dictionary[lstColumnName];
						array[num] = ConvertBdcValueToSafeArrayValue(fieldType, ParentList.ParentWeb, bFormatDates: false, fUTCToLocal, bConvertDateTimeToString: true, bThrowException: false, inputVal);
					}
					catch (InvalidOperationException ex2)
					{
						ULS.SendTraceTag(1700884788u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "External List: Attempt to access value of field '{0}' which does not exist, skipping. Exception: {1}", lstColumnName, ex2.ToString());
					}
					catch (HybridSsoAuthenticationException ex3)
					{
						if (ex3.CredentialEntryUrl != null)
						{
							throw new NeedHybridSsoCredentialsException(ex3.CredentialEntryUrl.AbsoluteUri);
						}
						throw new SPException(ex3.Message, ex3);
					}
					catch (AuthenticationException ex4)
					{
						if (ex4.CredentialEntryUrl != null)
						{
							throw new NeedSsoCredentialsException(BdcClientUtil.GetFullCredentialsUrl(ex4));
						}
						throw new SPException(ex4.Message, ex4);
					}
					catch (AccessDeniedException ex5)
					{
						throw new SPException(ex5.Message, ex5);
					}
					catch (RuntimeException ex6)
					{
						throw new SPException(ex6.Message, ex6);
					}
					num++;
				}
				if (CAMLSortFilter.EvaluateFilterTree(obj, array, dictColumnsUsed, ParentList))
				{
					mapRowOrdering.Add(lstEntityData.Count);
					lstEntityData.Add(array);
				}
			}
		}
		finally
		{
			entityInstanceEnumerator?.Close();
		}
		if (mapRowOrdering.Count == 0)
		{
			return;
		}
		CAMLSortFilter.EvaluateSortClauses(xdQueryView, lstEntityData, ParentList, ref dictColumnsUsed, ref mapRowOrdering);
		int mapRowOrderingFirstItemIndex = 0;
		if (!string.IsNullOrEmpty(firstRowId))
		{
			if (fBackwardsPaging)
			{
				for (num = 0; num < mapRowOrdering.Count; num++)
				{
					if (firstRowId.Equals((string)lstEntityData[mapRowOrdering[num]][dictColumnsUsed.Count - 1]))
					{
						bdcidNextPageRow = firstRowId;
						mapRowOrdering.RemoveRange(num, mapRowOrdering.Count - num);
						TrimMapRowOrderingItemsAtStart(mapRowOrdering, Math.Max(0, num - result), ref mapRowOrderingFirstItemIndex);
						break;
					}
				}
			}
			else
			{
				for (num = 0; num < mapRowOrdering.Count && !firstRowId.Equals((string)lstEntityData[mapRowOrdering[num]][dictColumnsUsed.Count - 1]); num++)
				{
				}
				if (num < mapRowOrdering.Count)
				{
					TrimMapRowOrderingItemsAtStart(mapRowOrdering, num, ref mapRowOrderingFirstItemIndex);
				}
				else if (firstRowIndex <= mapRowOrdering.Count)
				{
					TrimMapRowOrderingItemsAtStart(mapRowOrdering, Math.Max(0, firstRowIndex - 1), ref mapRowOrderingFirstItemIndex);
				}
				else
				{
					TrimMapRowOrderingItemsAtStart(mapRowOrdering, mapRowOrdering.Count, ref mapRowOrderingFirstItemIndex);
				}
			}
		}
		if (mapRowOrdering.Count > mapRowOrderingFirstItemIndex)
		{
			bdcidFirstRow = (string)lstEntityData[mapRowOrdering[mapRowOrderingFirstItemIndex]][dictColumnsUsed.Count - 1];
		}
		if (mapRowOrdering.Count > result + mapRowOrderingFirstItemIndex)
		{
			bdcidNextPageRow = (string)lstEntityData[mapRowOrdering[result + mapRowOrderingFirstItemIndex]][dictColumnsUsed.Count - 1];
			mapRowOrdering.RemoveRange(result + mapRowOrderingFirstItemIndex, mapRowOrdering.Count - (result + mapRowOrderingFirstItemIndex));
		}
		foreach (string key in dictionary.Keys)
		{
			if (dictionary[key] != SPFieldType.DateTime)
			{
				continue;
			}
			for (int i = 0; i < mapRowOrdering.Count; i++)
			{
				string text = (string)lstEntityData[mapRowOrdering[i]][dictColumnsUsed[key]];
				if (!string.IsNullOrEmpty(text))
				{
					DateTime dateTime = SPUtility.CreateSystemDateTimeFromXmlDataDateTimeFormat(text, fPreserveMilliseconds: true);
					lstEntityData[mapRowOrdering[i]][dictColumnsUsed[key]] = ConvertBdcValueToSafeArrayValue(SPFieldType.DateTime, ParentList.ParentWeb, fFormatDates, bUTCToLocal: false, bConvertDateTimeToString: true, bThrowException: false, dateTime);
				}
			}
		}
	}

	private void TrimMapRowOrderingItemsAtStart(List<int> mapRowOrdering, int count, ref int mapRowOrderingFirstItemIndex)
	{
		int num = 14;
		if (SPContext.Current != null && SPContext.Current.Site != null)
		{
			num = SPContext.Current.Site.CompatibilityLevel;
		}
		if (num >= 15)
		{
			mapRowOrdering.RemoveRange(0, count);
		}
		else
		{
			mapRowOrderingFirstItemIndex = count;
		}
	}

	private void CreateDataSourceSortFilterIfPossible(XmlDocument xdQueryView)
	{
		string sortingFilterName = string.Empty;
		IMethodInstance methodInstance = null;
		XmlNode xnMethodAndFilters = xdQueryView.SelectSingleNode("/View/Method");
		bool flag = xnMethodAndFilters != null;
		methodInstance = DetermineFinderByMethodXml(ref xnMethodAndFilters, setMethodNameIfNull: true);
		XmlNode xmlNode = xdQueryView.SelectSingleNode("View/Query/OrderBy");
		XmlNode xmlNode2 = xdQueryView.SelectSingleNode("View/ViewFields");
		if (!IsSortingFilterAvailable(methodInstance, ref sortingFilterName) || string.IsNullOrEmpty(sortingFilterName))
		{
			return;
		}
		ITypeDescriptorCollection returnFieldsTypeDescriptors = GetReturnFieldsTypeDescriptors(methodInstance);
		if (xmlNode != null && xmlNode.ChildNodes.Count == 1 && xmlNode2 != null && xmlNode2.ChildNodes.Count == 1)
		{
			XmlAttribute xmlAttribute = xmlNode.ChildNodes[0].Attributes["Name"];
			XmlAttribute xmlAttribute2 = xmlNode2.ChildNodes[0].Attributes["Name"];
			if (string.Equals(xmlAttribute.Value, xmlAttribute2.Value, StringComparison.OrdinalIgnoreCase))
			{
				XmlNode xmlNode3 = xdQueryView.SelectSingleNode("/View/RowLimit");
				int result = 0;
				if (xmlNode3 != null && int.TryParse(xmlNode3.InnerText, out result) && result != 0)
				{
					string limitFilterName = string.Empty;
					string value = result.ToString(CultureInfo.InvariantCulture);
					if (IsLimitFilterAvailable(methodInstance, ref limitFilterName) && !string.IsNullOrEmpty(value))
					{
						XmlElement xmlElement = xnMethodAndFilters.OwnerDocument.CreateElement("Filter");
						xmlElement.SetAttribute("Name", limitFilterName);
						xmlElement.SetAttribute("Value", value);
						xnMethodAndFilters.AppendChild(xmlElement);
					}
				}
			}
			if (!flag && xnMethodAndFilters != null)
			{
				XmlNode newChild = xdQueryView.ImportNode(xnMethodAndFilters, deep: true);
				xdQueryView.DocumentElement.AppendChild(newChild);
			}
		}
		bool flag2 = false;
		StringBuilder stringBuilder = new StringBuilder();
		XmlWriter xmlWriter = XmlWriter.Create(stringBuilder);
		List<string> list = new List<string>();
		if (xmlNode != null)
		{
			for (int i = 0; i < xmlNode.ChildNodes.Count; i++)
			{
				XmlNode xmlNode4 = xmlNode.ChildNodes[i];
				if (xmlNode4 == null || xmlNode4.Attributes == null)
				{
					break;
				}
				XmlAttribute xmlAttribute3 = xmlNode4.Attributes["Name"];
				if (xmlAttribute3 == null || !IsSortableParameterInEntity(returnFieldsTypeDescriptors, xmlAttribute3.Value) || list.Contains(xmlAttribute3.Value))
				{
					break;
				}
				if (!flag2)
				{
					flag2 = true;
					xmlWriter.WriteStartElement("Sort");
				}
				bool flag3 = xmlNode4.Attributes["Ascending"] == null || !string.Equals(xmlNode4.Attributes["Ascending"].Value, "FALSE", StringComparison.OrdinalIgnoreCase);
				xmlWriter.WriteStartElement("Param");
				xmlWriter.WriteAttributeString("Name", xmlAttribute3.Value);
				xmlWriter.WriteAttributeString("Ascending", flag3.ToString());
				xmlWriter.WriteEndElement();
				list.Add(xmlAttribute3.Value);
			}
		}
		if (flag2)
		{
			xmlWriter.WriteEndElement();
			xmlWriter.Flush();
		}
		string value2 = stringBuilder.ToString();
		if (!string.IsNullOrEmpty(value2))
		{
			XmlElement xmlElement2 = xnMethodAndFilters.OwnerDocument.CreateElement("Filter");
			xmlElement2.SetAttribute("Name", sortingFilterName);
			xmlElement2.SetAttribute("Value", value2);
			xnMethodAndFilters.AppendChild(xmlElement2);
		}
	}

	private static ITypeDescriptorCollection GetReturnFieldsTypeDescriptors(IMethodInstance mthdFinder)
	{
		ITypeDescriptorCollection result = null;
		IParameterCollection parameters = mthdFinder.GetMethod().GetParameters();
		foreach (IParameter item in parameters)
		{
			if (item.Direction == DirectionType.Return)
			{
				result = GetChildDescriptors(item.GetRootTypeDescriptor());
				break;
			}
		}
		return result;
	}

	private static ITypeDescriptorCollection GetChildDescriptors(ITypeDescriptor rootTypeDescr)
	{
		ITypeDescriptorCollection result = null;
		if (rootTypeDescr != null)
		{
			ITypeDescriptor typeDescriptor = rootTypeDescr;
			if (rootTypeDescr.IsCollection)
			{
				ITypeDescriptorCollection childTypeDescriptors = rootTypeDescr.GetChildTypeDescriptors();
				typeDescriptor = childTypeDescriptors[0];
			}
			result = typeDescriptor.GetChildTypeDescriptors();
		}
		return result;
	}

	private bool IsLimitFilterAvailable(IMethodInstance mthdinstFinder, ref string limitFilterName)
	{
		bool result = false;
		IFilterCollection filterCollection = null;
		filterCollection = mthdinstFinder.GetFilters();
		if (filterCollection != null && filterCollection.Count > 0)
		{
			foreach (IFilter item in filterCollection)
			{
				if (item.FilterDescriptor.Type == FilterType.Limit)
				{
					result = true;
					limitFilterName = item.FilterDescriptor.Name;
				}
			}
		}
		return result;
	}

	private bool IsSortingFilterAvailable(IMethodInstance mthdinstFinder, ref string sortingFilterName)
	{
		bool result = false;
		IFilterCollection filterCollection = null;
		filterCollection = mthdinstFinder.GetFilters();
		if (filterCollection != null && filterCollection.Count > 0)
		{
			foreach (IFilter item in filterCollection)
			{
				if (item.FilterDescriptor.Type == FilterType.Sorting)
				{
					result = true;
					sortingFilterName = item.FilterDescriptor.Name;
				}
			}
		}
		return result;
	}

	private bool IsSortableParameterInEntity(ITypeDescriptorCollection recordElementTypeDescriptorColl, string fieldName)
	{
		if (recordElementTypeDescriptorColl != null && recordElementTypeDescriptorColl.Count > 0)
		{
			foreach (ITypeDescriptor item in recordElementTypeDescriptorColl)
			{
				if (!string.Equals(item.Name, fieldName, StringComparison.OrdinalIgnoreCase))
				{
					continue;
				}
				INamedPropertyDictionary properties = item.GetProperties();
				if (properties.ContainsKey("Sortable"))
				{
					bool result = false;
					if (!bool.TryParse(properties["Sortable"].ToString(), out result))
					{
						return false;
					}
					return result;
				}
				return false;
			}
		}
		return false;
	}

	private void ChangeCAMLFiltersToDataSourceFilters(XmlDocument xdQueryView)
	{
		CAMLSortFilter.OperatorObject operatorObject = null;
		try
		{
			operatorObject = CAMLSortFilter.BuildFilterTree(xdQueryView, ParentList);
		}
		catch (SPException)
		{
			throw new SPException(SPResource.GetString("CAMLSortFilter_ErrorMsg_QueryError"));
		}
		if (operatorObject == null || !CAMLSortFilter.ContainsOnlyAndOperators(operatorObject))
		{
			return;
		}
		IMethodInstance methodInstance = null;
		IParameterCollection parameterCollection = null;
		IFilterCollection filterCollection = null;
		XmlNode xnMethodAndFilters = xdQueryView.SelectSingleNode("/View/Method");
		bool flag = xnMethodAndFilters != null;
		methodInstance = DetermineFinderByMethodXml(ref xnMethodAndFilters, setMethodNameIfNull: true);
		filterCollection = methodInstance.GetFilters();
		if (filterCollection == null || filterCollection.Count <= 0)
		{
			return;
		}
		parameterCollection = methodInstance.GetMethod().GetParameters();
		string empty = string.Empty;
		bool flag2 = false;
		foreach (IParameter item in parameterCollection)
		{
			if (item.Direction != DirectionType.In && item.Direction != DirectionType.InOut)
			{
				continue;
			}
			ITypeDescriptor rootTypeDescriptor = item.GetRootTypeDescriptor();
			if (rootTypeDescriptor == null)
			{
				return;
			}
			INamedPropertyDictionary properties = rootTypeDescriptor.GetProperties();
			if (!rootTypeDescriptor.IsFilterDescriptorSet)
			{
				continue;
			}
			IFilterDescriptor filterDescriptor = rootTypeDescriptor.GetFilterDescriptor();
			if (filterDescriptor == null || filterDescriptor.Type != FilterType.Comparison)
			{
				continue;
			}
			if (properties != null && properties.ContainsKey("LogicalOperatorWithPrevious"))
			{
				empty = ((string)properties["LogicalOperatorWithPrevious"]).Trim().ToUpper(CultureInfo.InvariantCulture);
				if (string.Equals(empty, "OR", StringComparison.OrdinalIgnoreCase))
				{
					return;
				}
			}
			else if (flag2)
			{
				return;
			}
			flag2 = true;
		}
		BuildMethodFilterNode(operatorObject, ref xnMethodAndFilters, filterCollection);
		if (!flag && xnMethodAndFilters != null)
		{
			XmlNode newChild = xdQueryView.ImportNode(xnMethodAndFilters, deep: true);
			xdQueryView.DocumentElement.AppendChild(newChild);
		}
	}

	private static void BuildMethodFilterNode(CAMLSortFilter.OperatorObject filterTree, ref XmlNode methodFilter, IFilterCollection filtCollection)
	{
		string text = string.Empty;
		string text2 = string.Empty;
		SPDataCompOp sPDataCompOp = SPDataCompOp.None;
		if (filterTree.opType == CAMLSortFilter.SPDataOperationType.Comparison)
		{
			sPDataCompOp = filterTree.opComp;
			if (filterTree.rhs != null && filterTree.rhs.opType == CAMLSortFilter.SPDataOperationType.FieldRef)
			{
				text = filterTree.rhs.value;
				if (filterTree.lhs != null && filterTree.lhs.opType == CAMLSortFilter.SPDataOperationType.Value)
				{
					text2 = filterTree.lhs.value;
				}
			}
			else if (filterTree.lhs != null && filterTree.lhs.opType == CAMLSortFilter.SPDataOperationType.FieldRef)
			{
				text = filterTree.lhs.value;
				if (filterTree.rhs != null && filterTree.rhs.opType == CAMLSortFilter.SPDataOperationType.Value)
				{
					text2 = filterTree.rhs.value;
				}
			}
		}
		else if (filterTree.opType == CAMLSortFilter.SPDataOperationType.Logical && filterTree.lhs != null && filterTree.rhs != null)
		{
			BuildMethodFilterNode(filterTree.rhs, ref methodFilter, filtCollection);
			BuildMethodFilterNode(filterTree.lhs, ref methodFilter, filtCollection);
		}
		if (string.IsNullOrEmpty(text2) || string.IsNullOrEmpty(text))
		{
			return;
		}
		foreach (IFilter item in filtCollection)
		{
			string name = item.FilterDescriptor.Name;
			string filterField = item.FilterDescriptor.FilterField;
			if (item.FilterDescriptor.Type == FilterType.Comparison)
			{
				if (item.FilterDescriptor.GetProperties().ContainsKey("Comparator"))
				{
					string value = item.FilterDescriptor.GetProperties()["Comparator"].ToString();
					if (Enum.TryParse<ComparisonFilter.Comparator>(value, ignoreCase: true, out var result) && string.Equals(filterField, text) && IsDataSrcFilterComparatorEqualToCAMLFilterComparator(result, sPDataCompOp))
					{
						AppendMethodFilterNode(methodFilter, name, text2);
					}
				}
			}
			else if (item.FilterDescriptor.Type == FilterType.Wildcard && sPDataCompOp == SPDataCompOp.Contains && string.Equals(filterField, text))
			{
				AppendMethodFilterNode(methodFilter, name, text2);
			}
		}
	}

	private static void AppendMethodFilterNode(XmlNode methodFilter, string dsFilterName, string filterFieldValue)
	{
		XmlElement xmlElement = methodFilter.OwnerDocument.CreateElement("Filter");
		xmlElement.SetAttribute("Name", dsFilterName);
		xmlElement.SetAttribute("Value", filterFieldValue);
		methodFilter.AppendChild(xmlElement);
	}

	private static bool IsDataSrcFilterComparatorEqualToCAMLFilterComparator(ComparisonFilter.Comparator dsFilterComparator, SPDataCompOp filterComparator)
	{
		bool result = false;
		switch (filterComparator)
		{
		case SPDataCompOp.Eq:
			if (dsFilterComparator == ComparisonFilter.Comparator.Equals)
			{
				result = true;
			}
			break;
		case SPDataCompOp.Neq:
			if (dsFilterComparator == ComparisonFilter.Comparator.NotEquals)
			{
				result = true;
			}
			break;
		case SPDataCompOp.Gt:
			if (dsFilterComparator == ComparisonFilter.Comparator.GreaterThan)
			{
				result = true;
			}
			break;
		case SPDataCompOp.Geq:
			if (dsFilterComparator == ComparisonFilter.Comparator.GreaterThanEquals)
			{
				result = true;
			}
			break;
		case SPDataCompOp.Lt:
			if (dsFilterComparator == ComparisonFilter.Comparator.LessThan)
			{
				result = true;
			}
			break;
		case SPDataCompOp.Leq:
			if (dsFilterComparator == ComparisonFilter.Comparator.LessThanEquals)
			{
				result = true;
			}
			break;
		default:
			result = false;
			break;
		}
		return result;
	}

	internal static object ConvertBdcValueToSafeArrayValue(SPFieldType fieldType, SPWeb web, bool bFormatDates, bool bUTCToLocal, bool bConvertDateTimeToString, bool bThrowException, object inputVal)
	{
		object obj = null;
		if (inputVal != DBNull.Value && inputVal != null)
		{
			switch (fieldType)
			{
			case SPFieldType.DateTime:
			{
				if (!(inputVal is DateTime dateTime))
				{
					break;
				}
				if (dateTime >= DateMinSuported && dateTime <= DateMaxSupported)
				{
					if (bFormatDates)
					{
						obj = SPUtility.FormatDate(web, dateTime, SPDateFormat.DateTime, bUTCToLocal);
						break;
					}
					DateTime dateTime2 = dateTime;
					if (bUTCToLocal)
					{
						SPContext context = SPContext.GetContext(web);
						SPTimeZone timeZone = context.RegionalSettings.TimeZone;
						dateTime2 = timeZone.UTCToLocalTime(dateTime2);
					}
					obj = ((!bConvertDateTimeToString) ? ((object)dateTime2) : dateTime2.ToString("yyyy-MM-dd HH:mm:ss:fff", CultureInfo.InvariantCulture));
					break;
				}
				string text = SPResource.GetString("ExternalDataLists_DateTimeOutOfRange", dateTime.ToString(CultureInfo.InvariantCulture));
				ULS.SendTraceTag(1664299881u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, text);
				BdcClientUtil.LogBcsErrorToUsageProvider(web, text);
				if (bThrowException)
				{
					throw new SPException(text);
				}
				return null;
			}
			case SPFieldType.Boolean:
				if (inputVal is bool)
				{
					obj = (((bool)inputVal) ? "1" : "0");
				}
				break;
			}
			if (obj == null)
			{
				obj = Convert.ToString(inputVal, CultureInfo.InvariantCulture);
			}
		}
		return obj;
	}

	internal string ToXml()
	{
		StringBuilder stringBuilder = new StringBuilder(256);
		stringBuilder.Append("<DataSource");
		bool flag = false;
		foreach (string key in m_dictprop.Keys)
		{
			string value = SPHttpUtility.XmlNameEncode(key);
			string value2 = SPHttpUtility.XmlValueEncode(m_dictprop[key]);
			if (!flag)
			{
				stringBuilder.Append(">");
				flag = true;
			}
			stringBuilder.Append("<Property Name=\"");
			stringBuilder.Append(value);
			stringBuilder.Append("\" Value=\"");
			stringBuilder.Append(value2);
			stringBuilder.Append("\"/>");
		}
		if (flag)
		{
			stringBuilder.Append("</DataSource>");
		}
		else
		{
			stringBuilder.Append("/>");
		}
		return stringBuilder.ToString();
	}

	internal void FromXml(string xml)
	{
		using StringReader input = new StringReader(xml);
		using XmlReader xmlDataReader = XmlReader.Create(input);
		FromXmlReader(xmlDataReader);
	}

	internal void FromXmlReader(XmlReader xmlDataReader)
	{
		m_dictprop.Clear();
		while (xmlDataReader.Read())
		{
			if (xmlDataReader.IsStartElement("Property"))
			{
				string attribute = xmlDataReader.GetAttribute("Name");
				string attribute2 = xmlDataReader.GetAttribute("Value");
				if (!string.IsNullOrEmpty(attribute) && PropertyWhiteList.ContainsKey(attribute))
				{
					m_dictprop.Add(attribute, attribute2);
				}
			}
		}
	}

	internal void Validate(SPWeb web)
	{
		ValidatePropertyPresent("LobSystemInstance");
		ValidatePropertyPresent("EntityNamespace");
		ValidatePropertyPresent("Entity");
		ValidatePropertyPresent("SpecificFinder");
		ValidateViewGroup(web);
	}

	private void ValidatePropertyPresent(string sPropName)
	{
		string value = null;
		if (!m_dictprop.TryGetValue(sPropName, out value) || string.IsNullOrEmpty(value))
		{
			string text = SPResource.GetString("ExternalDataLists_RequiredPropertyNotSpecified", sPropName);
			ULS.SendTraceTag(1731295079u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, text);
			throw new SPException(text);
		}
	}

	private void ValidateViewGroup(SPWeb web)
	{
		InitializeByEntityNameAndNamespace(web);
		if (Entity == null)
		{
			string text = SPResource.GetString("ExternalDataLists_EntityNotAvailableCreateFailed", EntityNamespace, EntityName);
			ULS.SendTraceTag(1664299882u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, text);
			throw new SPException(text);
		}
		IMethodInstance methodInstance = Entity.GetMethodInstances()[SpecificFinderName];
		if (methodInstance == null)
		{
			string text2 = SPResource.GetString("ExternalDataLists_SpecificFinderNotFound", EntityNamespace, EntityName, SpecificFinderName);
			ULS.SendTraceTag(1664299883u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, text2);
			BdcClientUtil.LogBcsErrorToUsageProvider(web, text2);
			throw new SPException(text2);
		}
		bool flag = false;
		IView specificFinderView = Entity.GetSpecificFinderView(SpecificFinderName);
		foreach (IMethodInstance value in Entity.GetMethodInstances(MethodInstanceType.Finder).Values)
		{
			IView finderView = Entity.GetFinderView(value.Name);
			if (SPExternalList.FinderHasSimpleFilters(value) && SPExternalList.MethodInViewGroup(Entity, value, finderView, specificFinderView))
			{
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			string text3 = SPResource.GetString("ExternalDataLists_FinderForViewGroupNotFound", SpecificFinderName, EntityNamespace, EntityName);
			ULS.SendTraceTag(1664299884u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, text3);
			BdcClientUtil.LogBcsErrorToUsageProvider(web, text3);
			throw new SPException(text3);
		}
	}

	private void DetermineViewGroupCapabilities()
	{
		m_fSupportsCreate = false;
		m_fSupportsRead = true;
		m_fSupportsUpdate = false;
		m_fSupportsDelete = false;
		m_fSupportsQuery = false;
		m_fHasCreator = false;
		m_fHasUpdater = false;
		m_fHasSubscriber = false;
		m_fHasUnsubscriber = false;
		try
		{
			IView specificFinderView = Entity.GetSpecificFinderView(SpecificFinderName);
			foreach (IMethodInstance value in Entity.GetMethodInstances().Values)
			{
				IView view = null;
				if (value.MethodInstanceType == MethodInstanceType.Creator)
				{
					m_fHasCreator = true;
					if (m_fSupportsCreate)
					{
						continue;
					}
					view = Entity.GetCreatorView(value.Name);
					if (SPExternalList.MethodInViewGroup(Entity, value, view, specificFinderView))
					{
						if (SPExternalList.ViewSupportsCreateOrUpdate(view, value.Name, SpecificFinderName))
						{
							if (m_mthdinstCreator == null || view.Fields.Count > m_viewCreator.Fields.Count)
							{
								m_mthdinstCreator = value;
								m_viewCreator = view;
							}
							m_fSupportsCreate = true;
						}
						else
						{
							ULS.SendTraceTag(1715036983u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Creator '{0}' skipped because it was determined to not be viable for external list item creation.", value.Name);
						}
					}
					else
					{
						ULS.SendTraceTag(1715036984u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Creator '{0}' skipped because it could not be determined to be in the ViewGroup induced by SpecificFinder '{1}'.", value.Name, SpecificFinderName);
					}
				}
				else if (value.MethodInstanceType == MethodInstanceType.Updater)
				{
					m_fHasUpdater = true;
					if (m_fSupportsUpdate)
					{
						continue;
					}
					view = Entity.GetUpdaterView(value.Name);
					if (SPExternalList.MethodInViewGroup(Entity, value, view, specificFinderView))
					{
						if (SPExternalList.ViewSupportsCreateOrUpdate(view, value.Name, SpecificFinderName))
						{
							if (m_mthdinstUpdater == null || view.Fields.Count > m_viewUpdater.Fields.Count)
							{
								m_mthdinstUpdater = value;
								m_viewUpdater = view;
							}
							m_fSupportsUpdate = true;
						}
						else
						{
							ULS.SendTraceTag(1715036985u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Updater '{0}' skipped because it was determined to not be viable for external list item updating.", value.Name);
						}
					}
					else
					{
						ULS.SendTraceTag(1715037025u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Updater '{0}' skipped because it could not be determined to be in the ViewGroup induced by SpecificFinder '{1}'.", value.Name, SpecificFinderName);
					}
				}
				else if (!m_fSupportsDelete && value.MethodInstanceType == MethodInstanceType.Deleter)
				{
					m_fSupportsDelete = true;
				}
				else if (!m_fSupportsQuery && value.MethodInstanceType == MethodInstanceType.Finder)
				{
					view = Entity.GetFinderView(value.Name);
					if (SPExternalList.MethodInViewGroup(Entity, value, view, specificFinderView))
					{
						if (SPExternalList.ViewHasViableFields(view, value.Name, SpecificFinderName))
						{
							m_fSupportsQuery = true;
							continue;
						}
						ULS.SendTraceTag(1715037026u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Finder '{0}' skipped because it was determined to not be viable for external lists.", value.Name);
					}
					else
					{
						ULS.SendTraceTag(1715037027u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Finder '{0}' skipped because it could not be determined to be in the ViewGroup induced by SpecificFinder '{1}'.", value.Name, SpecificFinderName);
					}
				}
				else if (value.MethodInstanceType == MethodInstanceType.EventSubscriber)
				{
					m_fHasSubscriber = true;
				}
				else if (value.MethodInstanceType == MethodInstanceType.EventUnsubscriber)
				{
					m_fHasUnsubscriber = true;
				}
			}
		}
		catch (HybridSsoAuthenticationException ex)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, ex.Message);
			if (ex.CredentialEntryUrl != null)
			{
				throw new NeedHybridSsoCredentialsException(ex.CredentialEntryUrl.AbsoluteUri);
			}
			throw new SPException(ex.Message, ex);
		}
		catch (AuthenticationException ex2)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, ex2.Message);
			if (ex2.CredentialEntryUrl != null)
			{
				throw new NeedSsoCredentialsException(BdcClientUtil.GetFullCredentialsUrl(ex2));
			}
			throw new SPException(ex2.Message, ex2);
		}
		catch (AccessDeniedException ex3)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, ex3.Message);
			throw new SPException(ex3.Message, ex3);
		}
		catch (RuntimeException ex4)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, ex4.Message);
			throw new SPException(ex4.Message, ex4);
		}
		catch (CommunicationException innerEx)
		{
			string text = SPResource.GetString("BDC_ServiceInternalError");
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, text);
			throw new SPException(text, innerEx);
		}
		catch (Exception ex5)
		{
			SPException ex6 = ex5 as SPException;
			MetadataObjectNotFoundException ex7 = ex5 as MetadataObjectNotFoundException;
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, ex5.Message);
			if (ex6 == null && ex7 == null)
			{
				throw;
			}
			ULS.SendTraceTag(1647457658u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "External List: Failed to determine ViewGroup capabilities. Exception: {0}", ex5.ToString());
			m_fEntityOffline = true;
			m_fSupportsCreate = false;
			m_fSupportsRead = false;
			m_fSupportsUpdate = false;
			m_fSupportsDelete = false;
			m_fSupportsQuery = false;
			m_fHasCreator = false;
			m_fHasUpdater = false;
		}
		if (m_mthdinstCreator != null)
		{
			ULS.SendTraceTag(1715037028u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "The Creator '{0}' was determined to be the most suitable Creator in the ViewGroup induced by SpecificFinder '{1}'.", m_mthdinstCreator.Name, SpecificFinderName);
		}
		if (m_mthdinstUpdater != null)
		{
			ULS.SendTraceTag(1715037029u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "The Updater '{0}' was determined to be the most suitable Updater in the ViewGroup induced by SpecificFinder '{1}'.", m_mthdinstUpdater.Name, SpecificFinderName);
		}
		string text2 = null;
		if (!m_fSupportsCreate)
		{
			text2 = SPResource.GetString("CreateNotSupportedForList", ParentList.Title, Entity.Name);
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, text2);
		}
		if (!m_fSupportsUpdate)
		{
			text2 = SPResource.GetString("UpdateNotSupportedForList", ParentList.Title, Entity.Name);
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, text2);
		}
		if (!m_fSupportsQuery)
		{
			text2 = SPResource.GetString("QueryNotSupportedForList", ParentList.Title, Entity.Name);
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, text2);
		}
		if (!m_fSupportsDelete)
		{
			text2 = SPResource.GetString("DeleteNotSupportedForList", ParentList.Title, Entity.Name);
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, text2);
		}
		m_fCapabilitiesDetermined = true;
	}

	internal void ScoutEntityFieldCollectionForViableSPFields(SPFieldCollection fldcollParent, out IFieldCollection fldcoll, out int[] rgifldViableSPFields, out int cfldViableSPFields, out AssociationManager assocmgr)
	{
		try
		{
			IFieldCollection fieldCollectionFromEntity = GetFieldCollectionFromEntity();
			int[] array = new int[fieldCollectionFromEntity.Count + 1];
			AssociationManager associationManager = new AssociationManager(fldcollParent);
			array[0] = -1;
			int num = 1;
			for (int i = 0; i < fieldCollectionFromEntity.Count; i++)
			{
				IField field = fieldCollectionFromEntity[i];
				Type typeField = null;
				string sSPFieldType = null;
				if (SPExternalList.IsFieldViableAsSPField(field, out typeField, out sSPFieldType))
				{
					array[num] = i;
					num++;
				}
				associationManager.HandleAssociationIfPresent(field);
			}
			fldcoll = fieldCollectionFromEntity;
			rgifldViableSPFields = array;
			cfldViableSPFields = num;
			assocmgr = associationManager;
		}
		catch (MetadataObjectNotFoundException ex)
		{
			ULS.SendTraceTag(1698065018u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "External List: Failed to determine field collection information. Exception: {0}", ex.ToString());
			string strMessage = SPResource.GetString("ExternalDataLists_ExternalDataSourceNotAvailable", ParentList.RootFolderUrl);
			throw new SPException(strMessage, ex);
		}
		catch (HybridSsoAuthenticationException ex2)
		{
			if (ex2.CredentialEntryUrl != null)
			{
				throw new NeedHybridSsoCredentialsException(ex2.CredentialEntryUrl.AbsoluteUri);
			}
			throw new SPException(ex2.Message, ex2);
		}
		catch (AuthenticationException ex3)
		{
			if (ex3.CredentialEntryUrl != null)
			{
				throw new NeedSsoCredentialsException(BdcClientUtil.GetFullCredentialsUrl(ex3));
			}
			throw new SPException(ex3.Message, ex3);
		}
		catch (AccessDeniedException ex4)
		{
			throw new SPException(ex4.Message, ex4);
		}
		catch (RuntimeException ex5)
		{
			throw new SPException(ex5.Message, ex5);
		}
		catch (CommunicationException innerEx)
		{
			throw new SPException(SPResource.GetString("BDC_ServiceInternalError"), innerEx);
		}
	}

	internal IMethodInstance DetermineFinderByMethodXml(XmlNode xnMethodAndFilters)
	{
		return DetermineFinderByMethodXml(ref xnMethodAndFilters, setMethodNameIfNull: false);
	}

	private IMethodInstance DetermineFinderByMethodXml(ref XmlNode xnMethodAndFilters, bool setMethodNameIfNull)
	{
		IEntity entity = Entity;
		IMethodInstance value = null;
		string text = null;
		if (xnMethodAndFilters == null)
		{
			value = GetDefaultFinderForViewGroup(Entity, SpecificFinderName);
			if (value == null)
			{
				throw new InvalidOperationException(SPResource.GetString("ExternalDataLists_NoDefaultFinderForViewGroup", SpecificFinderName, EntityNamespace, EntityName));
			}
			text = value.Name;
			if (setMethodNameIfNull)
			{
				XmlDocument xmlDocument = new XmlDocument();
				XmlNode xmlNode = xmlDocument.CreateNode(XmlNodeType.Element, string.Empty, "Method", string.Empty);
				XmlAttribute xmlAttribute = xmlDocument.CreateAttribute("Name");
				xmlAttribute.Value = text;
				xmlNode.Attributes.Append(xmlAttribute);
				xnMethodAndFilters = xmlNode;
			}
		}
		else
		{
			XmlAttribute xmlAttribute2 = xnMethodAndFilters.Attributes["Name"];
			if (xmlAttribute2 == null)
			{
				throw new InvalidOperationException(SPResource.GetString("ExternalDataLists_NoFinderSpecifiedInQuery", xnMethodAndFilters.OuterXml));
			}
			text = xmlAttribute2.Value;
			INamedMethodInstanceDictionary methodInstances = entity.GetMethodInstances(MethodInstanceType.Finder);
			bool flag = false;
			if (methodInstances.TryGetValue(text, out value))
			{
				IView finderView = Entity.GetFinderView(value.Name);
				IView specificFinderView = Entity.GetSpecificFinderView(SpecificFinderName);
				if (SPExternalList.MethodInViewGroup(Entity, value, finderView, specificFinderView))
				{
					flag = true;
				}
			}
			if (!flag)
			{
				throw new InvalidOperationException(SPResource.GetString("ExternalDataLists_InvalidFinderName", text, SpecificFinderName, EntityNamespace, EntityName));
			}
		}
		return value;
	}

	private IEntityInstanceEnumerator GetEntityInstanceEnumerator(XmlNode xnMethodAndFilters)
	{
		try
		{
			IEntity entity = Entity;
			IMethodInstance methodInstance = null;
			IFilterCollection filterCollection = null;
			string text = null;
			methodInstance = DetermineFinderByMethodXml(xnMethodAndFilters);
			text = methodInstance.Name;
			filterCollection = methodInstance.GetFilters();
			XmlNodeList xmlNodeList = null;
			if (xnMethodAndFilters != null)
			{
				xmlNodeList = xnMethodAndFilters.SelectNodes("Filter");
			}
			if (xmlNodeList != null && xmlNodeList.Count > 0)
			{
				SetFilterValues(text, filterCollection, xmlNodeList);
			}
			else
			{
				StackTrace stackTrace = new StackTrace(fNeedFileInfo: true);
				ULS.SendTraceTag(960061748u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "External Lists: Using the default Filter settings for Finder '{0}'in Entity '{1}' of EntityNamespace '{2}'. This will likely result in significant performance degradation.  Stack trace {3}", SpecificFinderName, EntityName, EntityNamespace, stackTrace.ToString());
			}
			return entity.FindFiltered(filterCollection, methodInstance.Name, LobSystemInstance);
		}
		catch (HybridSsoAuthenticationException ex)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, ex.Message);
			if (ex.CredentialEntryUrl != null)
			{
				throw new NeedHybridSsoCredentialsException(ex.CredentialEntryUrl.AbsoluteUri);
			}
			throw new SPException(ex.Message, ex);
		}
		catch (AuthenticationException ex2)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, ex2.Message);
			if (ex2.CredentialEntryUrl != null)
			{
				throw new NeedSsoCredentialsException(BdcClientUtil.GetFullCredentialsUrl(ex2));
			}
			throw new SPException(ex2.Message, ex2);
		}
		catch (AccessDeniedException ex3)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, ex3.Message);
			throw new SPException(ex3.Message, ex3);
		}
		catch (CommunicationException innerEx)
		{
			string text2 = SPResource.GetString("BDC_ServiceInternalError");
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, text2);
			throw new SPException(text2, innerEx);
		}
		catch (RuntimeException ex4)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, ex4.Message);
			throw new SPException(ex4.Message, ex4);
		}
	}

	internal IEntityInstance GetEntityInstance(string bdcid)
	{
		CheckUserIsAuthorized(SPBasePermissions.ViewListItems);
		IEntityInstance entityInstance = null;
		string text = string.Format(CultureInfo.InvariantCulture, "SPListDataSource.GetEntityInstance: EntityNamespace '{0}' Entity '{1}' BdcIdentity '{2}'.", new object[3] { EntityNamespace, EntityName, bdcid });
		ULS.SendTraceTag(1651600179u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, text);
		using (new SPMonitoredScope(text, 60000u, new SPSqlQueryCounter(0), new SPRequestUsageCounter(0)))
		{
			return GetEntityInstanceInternal(bdcid);
		}
	}

	internal IEntityInstance GetEntityInstanceInternal(string bdcid)
	{
		IEntity entity = Entity;
		IEntityInstance entityInstance = null;
		try
		{
			object[] identifierValues = Microsoft.SharePoint.BusinessData.Infrastructure.EntityInstanceIdEncoder.DecodeEntityInstanceId(bdcid);
			Identity identity = new Identity(identifierValues);
			return entity.FindSpecific(identity, SpecificFinderName, LobSystemInstance);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(964325176u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "External List: Failed to find the Entity given BdcIdentity value '{0}' using SpecificFinder '{1}' in Entity '{2}' of EntityNamespace '{3}' and LobSystemInstance '{4}'.", bdcid, SpecificFinderName, EntityName, EntityNamespace, LobSystemInstanceName);
			string error = SPResource.GetString("FailedToReadEntityInstance", bdcid, SpecificFinderName, EntityName, EntityNamespace, LobSystemInstanceName, ex.Message);
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, error);
			if (ex is InvalidOperationException)
			{
				SPException ex2 = new SPException(SPResource.GetString("ItemGone"), ex);
				ex2.ErrorCode = -2130575338;
				throw ex2;
			}
			if (ex is ObjectNotFoundException)
			{
				SPException ex3 = new SPException(SPResource.GetString("ExternalDataLists_ItemGone"), ex);
				ex3.ErrorCode = -2130575338;
				throw ex3;
			}
			if (ex is RuntimeException)
			{
				throw new SPException(ex.Message, ex);
			}
			if (ex is CommunicationException)
			{
				throw new SPException(SPResource.GetString("BDC_ServiceInternalError"), ex);
			}
			throw;
		}
	}

	internal SPListItem GetListItemByBdcIdentity(SPListItemCollection itemcoll, string bdcid)
	{
		SPListItem sPListItem = null;
		string text = string.Format(CultureInfo.InvariantCulture, "SPListDataSource.GetListItemByBdcIdentity: EntityNamespace '{0}' Entity '{1}', BdcIdentity '{2}'.", new object[3] { EntityNamespace, EntityName, bdcid });
		ULS.SendTraceTag(1651600180u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, text);
		using (new SPMonitoredScope(text, 60000u, new SPSqlQueryCounter(0), new SPRequestUsageCounter(0)))
		{
			return new SPListItem(itemcoll, bdcid, -1);
		}
	}

	internal SPListItem GetListItemByEntityInstance(SPListItemCollection itemcoll, IEntityInstance entityInstance)
	{
		if (entityInstance.Entity == null)
		{
			throw new InvalidOperationException("EntityInstance not associated with any Entity");
		}
		if (entityInstance.Entity.Name != EntityName || entityInstance.Entity.Namespace != EntityNamespace)
		{
			throw new InvalidOperationException("entityInstance does not belong to this list");
		}
		SPListItem sPListItem = null;
		Identity identity = entityInstance.GetIdentity();
		string text = string.Format(CultureInfo.InvariantCulture, "SPListDataSource.GetListItemByBdcIdentity: EntityNamespace '{0}' Entity '{1}', InstanceId '{2}'.", new object[3]
		{
			EntityNamespace,
			EntityName,
			(identity != null) ? identity.Serialize() : "null"
		});
		ULS.SendTraceTag(832976u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, text);
		using (new SPMonitoredScope(text, 60000u, new SPSqlQueryCounter(0), new SPRequestUsageCounter(0)))
		{
			return new SPListItem(itemcoll, entityInstance, -1);
		}
	}

	internal string InsertItem(SPListItem itemToInsert, IDictionary dictValues)
	{
		CheckUserIsAuthorized(SPBasePermissions.AddListItems);
		IEntity entity = Entity;
		if (!SupportsCreate)
		{
			throw new InvalidOperationException(SPResource.GetString("ExternalDataLists_CreateNotSupported", ParentList.RootFolderUrl, EntityName, EntityNamespace));
		}
		string text = string.Format(CultureInfo.InvariantCulture, "SPListDataSource.InsertItem: EntityNamespace '{0}' Entity '{1}'.", new object[2] { EntityNamespace, EntityName });
		ULS.SendTraceTag(1651600183u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, text);
		string text2 = null;
		using (new SPMonitoredScope(text, 60000u, new SPSqlQueryCounter(0), new SPRequestUsageCounter(0)))
		{
			IFieldValueDictionary defaultValues = m_viewCreator.GetDefaultValues();
			foreach (DictionaryEntry dictValue in dictValues)
			{
				string text3 = dictValue.Key as string;
				if (!text3.StartsWith("bdilid_", StringComparison.Ordinal))
				{
					SPWeb parentWeb = ParentList.ParentWeb;
					string text4 = SPExternalList.ComputeBdcFieldNameFromSPFieldName(parentWeb, text3);
					SPField field = itemToInsert.Fields.GetField(text3, bThrowException: false);
					if (field == null)
					{
						throw new InvalidOperationException(SPResource.GetString("ExternalDataLists_FieldNotFound", text4, EntityNamespace, EntityName));
					}
					if (field is SPBusinessDataField bdil)
					{
						FillBusinessDataForeignKeyFields(bdil, defaultValues, dictValues, fForCreate: true);
						continue;
					}
					object value = dictValue.Value;
					ULS.SendTraceTag(1668231476u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Setting the field '{0}' to value '{1}'.", text4, (value != null) ? value.ToString() : "(null)");
					FillOneFieldValue(field, m_viewCreator, text4, value, defaultValues);
				}
			}
			try
			{
				Identity identity = entity.Create(defaultValues, LobSystemInstance);
				object[] identifierValues = identity.GetIdentifierValues();
				text2 = Microsoft.SharePoint.BusinessData.Infrastructure.EntityInstanceIdEncoder.EncodeEntityInstanceId(identifierValues);
				ULS.SendTraceTag(1718171256u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "New item created for Entity '{0}' with namespace '{1}', ID is '{2}'", EntityName, EntityNamespace, text2);
				return text2;
			}
			catch (CommunicationException ex)
			{
				string text5 = SPResource.GetString("BDC_ServiceInternalError");
				ULS.SendTraceTag(1418520u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "{0} : Exception was: {1}", text5, ex.ToString());
				BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, text5);
				throw new SPException(text5, ex);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1668231477u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Failed to create entity instance for the entity with EntityNamespace '" + EntityNamespace + "' EntityName '" + EntityName + "'." + ((ex2 == null) ? "" : (" Exception was: " + ex2.ToString())));
				string text6 = SPResource.GetString("ExternalDataLists_FailedCreateWithFields", EntityName, EntityNamespace, ex2.Message);
				BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, text6);
				SPException ex3 = new SPException(text6, ex2);
				throw ex3;
			}
		}
	}

	internal Identity CreateEntityInstance(IDictionary dictFieldValues)
	{
		CheckUserIsAuthorized(SPBasePermissions.AddListItems);
		Identity identity = null;
		string text = string.Format(CultureInfo.InvariantCulture, "SPListDataSource.CreateEntityInstance: EntityNamespace '{0}' Entity '{1}'.", new object[2] { EntityNamespace, EntityName });
		ULS.SendTraceTag(1651600181u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, text);
		if (!SupportsCreate)
		{
			throw new InvalidOperationException(SPResource.GetString("ExternalDataLists_CreateNotSupported", ParentList.RootFolderUrl, EntityName, EntityNamespace));
		}
		using (new SPMonitoredScope(text, 60000u, new SPSqlQueryCounter(0), new SPRequestUsageCounter(0)))
		{
			IFieldValueDictionary defaultValues = m_viewCreator.GetDefaultValues();
			Hashtable hashtable = new Hashtable(dictFieldValues.Count);
			SPWeb parentWeb = ParentList.ParentWeb;
			foreach (DictionaryEntry dictFieldValue in dictFieldValues)
			{
				hashtable[SPExternalList.ComputeBdcFieldNameFromSPFieldName(parentWeb, dictFieldValue.Key as string)] = dictFieldValue.Value;
			}
			BdcClientUtil.FillValues(m_viewCreator, defaultValues, hashtable);
			try
			{
				identity = Entity.Create(defaultValues, LobSystemInstance);
				string text2 = identity.Serialize();
				ULS.SendTraceTag(1718892911u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "New item created for Entity '{0}' with namespace '{1}', ID is '{2}'", EntityName, EntityNamespace, text2);
				return identity;
			}
			catch (CommunicationException ex)
			{
				string text3 = SPResource.GetString("BDC_ServiceInternalError");
				ULS.SendTraceTag(1418521u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "{0} : Exception was: {1}", text3, ex.ToString());
				BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, text3);
				throw new SPException(text3, ex);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1718052913u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Failed to create entity instance for the entity with EntityNamespace '" + EntityNamespace + "' EntityName '" + EntityName + "'." + ((ex2 == null) ? "" : (" Exception was: " + ex2.ToString())));
				string text4 = SPResource.GetString("ExternalDataLists_FailedCreateWithFields", EntityName, EntityNamespace, ex2.Message);
				BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, text4);
				SPException ex3 = new SPException(text4, ex2);
				throw ex3;
			}
		}
	}

	internal void UpdateEntityInstance(string bdcid, SPListItem itemToUpdate, IDictionary dictFieldValues)
	{
		CheckUserIsAuthorized(SPBasePermissions.EditListItems);
		IEntityInstance entityInstance = ((itemToUpdate != null && itemToUpdate.EntityInstance != null) ? itemToUpdate.EntityInstance : GetEntityInstance(bdcid));
		if (entityInstance == null)
		{
			throw new InvalidOperationException(SPResource.GetString("ExternalDataLists_CannotFindInstanceToUpdate", bdcid, EntityNamespace, EntityName));
		}
		FillEntityInstanceFieldValues(bdcid, itemToUpdate, entityInstance, dictFieldValues);
		try
		{
			entityInstance.Update();
		}
		catch (CommunicationException ex)
		{
			string text = SPResource.GetString("BDC_ServiceInternalError");
			ULS.SendTraceTag(1418522u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "{0} : Exception was: {1}", text, ex.ToString());
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, text);
			throw new SPException(text, ex);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1680880237u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Failed to update entity instance with fields for the entity with EntityNamespace '" + EntityNamespace + "' EntityName '" + EntityName + "'." + ((ex2 == null) ? "" : (" Exception was: " + ex2.ToString())));
			string text2 = SPResource.GetString("ExternalDataLists_FailedUpdateWithFields", EntityName, EntityNamespace, ex2.Message);
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, text2);
			SPException ex3 = new SPException(text2, ex2);
			throw ex3;
		}
	}

	internal Identity FindMatchingEntity(string fldnm, object objFieldValue, CompareDelegate cmpdel)
	{
		CheckUserIsAuthorized(SPBasePermissions.ViewListItems);
		Identity identity = null;
		string text = string.Format(CultureInfo.InvariantCulture, "SPListDataSource.FindMatchingEntity: EntityNamespace '{0}' Entity '{1}' Field '{2}' Value '{3}'.", EntityNamespace, EntityName, fldnm, (objFieldValue != null) ? objFieldValue.ToString() : "<null>");
		ULS.SendTraceTag(1651600184u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, text);
		using (new SPMonitoredScope(text, 60000u, new SPSqlQueryCounter(0), new SPRequestUsageCounter(0)))
		{
			return FindMatchingEntityInternal(fldnm, objFieldValue, cmpdel);
		}
	}

	private Identity FindMatchingEntityInternal(string fieldName, object objFieldValue, CompareDelegate cmpdel)
	{
		Identity identity = null;
		IEntity entity = Entity;
		object obj = null;
		bool flag = fieldName == "BdcIdentity";
		try
		{
			IFilterCollection defaultFinderFilters = entity.GetDefaultFinderFilters();
			foreach (IFilter item in defaultFinderFilters)
			{
				if (item.FilterDescriptor.FilterField == fieldName && item.FilterDescriptor.Type == FilterType.Comparison && item is ComparisonFilter { Operator: ComparisonFilter.Comparator.Equals } comparisonFilter)
				{
					comparisonFilter.Value = objFieldValue;
				}
			}
			bool flag2 = false;
			using IEntityInstanceEnumerator entityInstanceEnumerator = entity.FindFiltered(defaultFinderFilters, LobSystemInstance);
			try
			{
				string text = SPExternalList.ComputeBdcFieldNameFromSPFieldName(ParentList.ParentWeb, fieldName);
				while (entityInstanceEnumerator.MoveNext())
				{
					IEntityInstance current2 = entityInstanceEnumerator.Current;
					if (current2 == null)
					{
						continue;
					}
					if (objFieldValue != null && !flag2)
					{
						if (!flag)
						{
							Type typeByDotNotation = FieldValueHelpers.GetTypeByDotNotation(current2.ViewDefinition, text);
							if (objFieldValue.GetType() != typeByDotNotation)
							{
								try
								{
									string value = (string)Convert.ChangeType(objFieldValue, typeof(string), CultureInfo.CurrentCulture);
									objFieldValue = BdcClientUtil.ChangeType(value, typeByDotNotation, CultureInfo.CurrentCulture);
								}
								catch
								{
								}
							}
						}
						flag2 = true;
					}
					if (!flag)
					{
						string fieldDotNotation = Microsoft.BusinessData.Infrastructure.Util.EscapeDotNotationPath(text);
						obj = current2[fieldDotNotation];
					}
					else
					{
						obj = Microsoft.SharePoint.BusinessData.Infrastructure.EntityInstanceIdEncoder.EncodeEntityInstanceId(current2.GetIdentity().GetIdentifierValues());
					}
					if (cmpdel("Equal", obj, objFieldValue))
					{
						identity = current2.GetIdentity();
						break;
					}
				}
			}
			finally
			{
				entityInstanceEnumerator?.Close();
			}
		}
		catch (CommunicationException ex)
		{
			string text2 = SPResource.GetString("BDC_ServiceInternalError");
			ULS.SendTraceTag(1418523u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Unexpected, "{0} : Exception was: {1}", text2, ex.ToString());
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, text2);
			throw new SPException(text2, ex);
		}
		catch (Exception)
		{
			string text3 = SPResource.GetString("WorkflowExternalDataFindListItemError");
			ULS.SendTraceTag(1701589624u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "{0}", text3);
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, text3);
			throw;
		}
		if (identity == null)
		{
			string text4 = SPResource.GetString("WorkflowExternalDataFindListItemError");
			ULS.SendTraceTag(1701589625u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "{0}", text4);
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, text4);
		}
		return identity;
	}

	internal object GetFieldValue(Identity idEntityInstance, string fldnm)
	{
		CheckUserIsAuthorized(SPBasePermissions.ViewListItems);
		object obj = null;
		string text = string.Format(CultureInfo.InvariantCulture, "SPListDataSource.GetFieldValue: EntityNamespace '{0}' Entity '{1}' Identity '{2}' Field '{3}'.", EntityNamespace, EntityName, idEntityInstance.Serialize(), fldnm);
		ULS.SendTraceTag(1651600185u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, text);
		using (new SPMonitoredScope(text, 60000u, new SPSqlQueryCounter(0), new SPRequestUsageCounter(0)))
		{
			IEntityInstance entityInstance = Entity.FindSpecific(idEntityInstance, LobSystemInstance);
			string unescaped = SPExternalList.ComputeBdcFieldNameFromSPFieldName(ParentList.ParentWeb, fldnm);
			string fieldDotNotation = Microsoft.BusinessData.Infrastructure.Util.EscapeDotNotationPath(unescaped);
			return entityInstance[fieldDotNotation];
		}
	}

	internal Identity GetNewItemValidIdentity(IDictionary dictItemProperties)
	{
		Identity result = null;
		IEntity entity = Entity;
		int identifierCount = entity.GetIdentifierCount();
		if (0 < identifierCount)
		{
			object[] array = new object[identifierCount];
			IIdentifierCollection identifiers = entity.GetIdentifiers();
			bool flag = false;
			for (int i = 0; i < identifierCount; i++)
			{
				if (dictItemProperties.Contains(identifiers[i].Name))
				{
					array[i] = dictItemProperties[identifiers[i].Name];
					continue;
				}
				flag = true;
				break;
			}
			if (!flag)
			{
				result = new Identity(array);
			}
		}
		return result;
	}

	internal void FillOneFieldValue(SPField fld, IView view, string bdcfldnm, object objRawFieldValue, IFieldValueDictionary dictFields)
	{
		object value = null;
		string text = Microsoft.BusinessData.Infrastructure.Util.EscapeDotNotationPath(bdcfldnm);
		if (objRawFieldValue != null)
		{
			ITypeDescriptor typeDescriptorByDotNotation = FieldValueHelpers.GetTypeDescriptorByDotNotation(view, text);
			INamedPropertyDictionary properties = typeDescriptorByDotNotation.GetProperties();
			Type dotNetType = typeDescriptorByDotNotation.GetParameter().TypeReflector.GetDotNetType(typeDescriptorByDotNotation);
			object value2 = null;
			string text2 = objRawFieldValue as string;
			if (properties.TryGetValue("SPCustomFieldType", out value2) && text2 != null)
			{
				value = ((fld.Type != SPFieldType.Geolocation || !(dotNetType != null) || !(dotNetType == typeof(string)) || text2 == null) ? fld.GetFieldValue(text2) : fld.GetValidatedString(text2));
			}
			else if (dotNetType != null)
			{
				try
				{
					bool flag = false;
					if (IsDateTimeType(dotNetType) && text2 != null)
					{
						flag = DateTime.TryParse(text2, out var result);
						if (flag)
						{
							result = result.ToUniversalTime();
							value = result;
						}
					}
					if (!flag)
					{
						value = BdcClientUtil.ChangeType(objRawFieldValue, dotNetType, CultureInfo.InvariantCulture);
					}
				}
				catch (Exception ex)
				{
					string text3 = ((objRawFieldValue != null) ? objRawFieldValue.ToString() : "(null)");
					LogInvalidFieldValue(ex, dotNetType, text3, bdcfldnm);
					if (ex is InvalidCastException || ex is FormatException || ex is OverflowException)
					{
						string strMessage = SPResource.GetString("ExternalDataLists_FieldValueConversionFailed", text3, dotNetType.FullName, bdcfldnm, EntityName, EntityNamespace, ex.Message);
						SPException ex2 = new SPException(strMessage, ex);
						throw ex2;
					}
					throw;
				}
			}
		}
		dictFields[text] = value;
	}

	internal void FillEntityInstanceFieldValues(string bdcidItemToUpdate, SPListItem itemToUpdate, IEntityInstance entinstItemToFill, IDictionary dictValues)
	{
		IView viewDefinition = entinstItemToFill.ViewDefinition;
		SPWeb parentWeb = ParentList.ParentWeb;
		foreach (DictionaryEntry dictValue in dictValues)
		{
			string text = dictValue.Key as string;
			string text2 = SPExternalList.ComputeBdcFieldNameFromSPFieldName(parentWeb, text);
			object value = dictValue.Value;
			SPField sPField = null;
			if (itemToUpdate != null)
			{
				sPField = itemToUpdate.Fields.GetField(text, bThrowException: false);
				if (sPField == null)
				{
					throw new InvalidOperationException(SPResource.GetString("ExternalDataLists_FieldToUpdateNotFoundOnItem", text2, bdcidItemToUpdate, EntityNamespace, EntityName));
				}
			}
			if (!text.StartsWith("bdilid_", StringComparison.Ordinal))
			{
				if (sPField is SPBusinessDataField bdil)
				{
					FillBusinessDataForeignKeyFields(bdil, entinstItemToFill, dictValues, fForCreate: false);
					continue;
				}
				ULS.SendTraceTag(1664639850u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Setting the field '{0}' to value '{1}'.", text, (value != null) ? value.ToString() : "(null)");
				FillOneFieldValue(sPField, viewDefinition, text2, value, entinstItemToFill);
			}
		}
	}

	internal void UpdateItem(SPListItem itemToUpdate, IDictionary dictValues)
	{
		if (!SupportsUpdate)
		{
			throw new InvalidOperationException(SPResource.GetString("ExternalDataLists_UpdateNotSupported", SpecificFinderName, EntityNamespace, EntityName));
		}
		string bdcid = (string)itemToUpdate["BdcIdentity"];
		UpdateEntityInstance(bdcid, itemToUpdate, dictValues);
	}

	internal void DeleteItem(string bdcid)
	{
		CheckUserIsAuthorized(SPBasePermissions.DeleteListItems);
		if (!SupportsDelete)
		{
			throw new InvalidOperationException(SPResource.GetString("ExternalDataLists_DeleteNotSupported", SpecificFinderName, EntityNamespace, EntityName));
		}
		string text = string.Format(CultureInfo.InvariantCulture, "SPListDataSource.DeleteItem: EntityNamespace '{0}' Entity '{1}' Identity '{2}'.", new object[3] { EntityNamespace, EntityName, bdcid });
		ULS.SendTraceTag(1651600433u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, text);
		using (new SPMonitoredScope(text, 60000u, new SPSqlQueryCounter(0), new SPRequestUsageCounter(0)))
		{
			IEntityInstance entityInstance = GetEntityInstance(bdcid);
			if (entityInstance == null)
			{
				throw new InvalidOperationException(SPResource.GetString("ExternalDataLists_CannotFindInstanceToDelete", bdcid, EntityNamespace, EntityName));
			}
			entityInstance.Delete();
		}
	}

	internal void CheckUserIsAuthorized(SPBasePermissions perms)
	{
		bool flag = ParentList.DoesUserHavePermissions(perms);
		if (flag && !ImpersonatingRemoteUser())
		{
			flag = BdcClientUtil.CheckSupportedAuthConfiguration(LobSystemInstance);
			if (!flag)
			{
				ULS.SendTraceTag(1731685685u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "External List: User passes list permissions check, but an unsupported authentication configuration was identified. Operation disallowed.");
			}
		}
		if (!flag)
		{
			SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
		}
	}

	private static void EnsurePropertyWhiteListDict()
	{
		if (s_dictpropWhiteList == null)
		{
			Dictionary<string, bool> dictionary = new Dictionary<string, bool>();
			dictionary.Add("MetadataCatalogFileName", value: true);
			dictionary.Add("LobSystemInstance", value: true);
			dictionary.Add("EntityNamespace", value: true);
			dictionary.Add("Entity", value: true);
			dictionary.Add("SpecificFinder", value: true);
			Interlocked.CompareExchange(ref s_dictpropWhiteList, dictionary, null);
		}
	}

	internal static IMethodInstance GetDefaultFinderForViewGroup(IEntity entity, string sSpecificFinderName)
	{
		IView specificFinderView = entity.GetSpecificFinderView(sSpecificFinderName);
		foreach (IMethodInstance value in entity.GetMethodInstances(MethodInstanceType.Finder).Values)
		{
			IView finderView = entity.GetFinderView(value.Name);
			if (value.IsDefault && SPExternalList.MethodInViewGroup(entity, value, finderView, specificFinderView))
			{
				return value;
			}
		}
		return null;
	}

	private IFieldCollection GetFieldCollectionFromEntity()
	{
		IEntity entity = Entity;
		IMethodInstance methodInstance = entity.GetMethodInstance(SpecificFinderName, MethodInstanceType.SpecificFinder);
		IView specificFinderView = entity.GetSpecificFinderView(methodInstance.Name);
		return specificFinderView.Fields;
	}

	private void SetFilterValues(string sFinderName, IFilterCollection filtcoll, XmlNodeList xnlFilters)
	{
		Dictionary<string, IFilter> dictionary = new Dictionary<string, IFilter>(filtcoll.Count);
		foreach (IFilter item in filtcoll)
		{
			dictionary.Add(item.FilterDescriptor.Name, item);
		}
		foreach (XmlNode xnlFilter in xnlFilters)
		{
			string text = SPUtility.XmlGetAttrVal(xnlFilter, "Name");
			string text2 = SPUtility.XmlGetAttrVal(xnlFilter, "Value");
			if (text2 != null)
			{
				IFilter value = null;
				if (dictionary.TryGetValue(text, out value))
				{
					SetFilterValue(sFinderName, text, value, text2);
					continue;
				}
				ULS.SendTraceTag(1664443762u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "External List: Attempt to set Filter '{0}' to value '{1}', but no Filter by that name exists on Method '{2}' in Entity '{3}' of EntityNamespace '{4}'. Skipping its configuration. This will likely result in performance degradation.", text, text2, sFinderName, EntityName, EntityNamespace);
				string error = SPResource.GetString("FilterNotFoundOnMethod", text, text2, sFinderName, EntityName, EntityNamespace);
				BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, error);
			}
		}
	}

	private void SetFilterValue(string sFinderName, string sFilterName, IFilter filt, string sValue)
	{
		if (!(filt is IUserInputFilter userInputFilter))
		{
			ULS.SendTraceTag(1701131619u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "External List: The given filter '{0}' on Method '{1}' in Entity '{2}' of EntityNamespace '{4}' is not a user input filter. Skipping its configuration. This may result in performance degradation.", sFilterName, sFinderName, EntityName, EntityNamespace);
			string error = SPResource.GetString("FilterIsNotUserInput", sFilterName, sFinderName, EntityName, EntityNamespace);
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, error);
			return;
		}
		if (userInputFilter.ValueCount > 1)
		{
			ULS.SendTraceTag(960061749u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "External List: The Filter '{0}' for Finder '{1}' in Entity '{2}' of EntityNamespace '{3}' takes more than one value ({4}). Skipping its configuration. This may result in performance degradation.", sFilterName, sFinderName, EntityName, EntityNamespace, userInputFilter.ValueCount);
			string error2 = SPResource.GetString("FilterIsMultiValued", sFilterName, sFinderName, EntityName, EntityNamespace, userInputFilter.ValueCount);
			BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, error2);
			return;
		}
		if (filt is WildcardFilter wildcardFilter)
		{
			wildcardFilter.SystemIndependentValue = sValue;
			return;
		}
		Type valueType = userInputFilter.GetValueType();
		object obj = null;
		if (IsDateTimeType(valueType))
		{
			DateTimeStyles styles = DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal;
			if (DateTime.TryParse(sValue, CultureInfo.InvariantCulture, styles, out var result))
			{
				obj = result;
			}
		}
		if (obj == null)
		{
			try
			{
				obj = BdcClientUtil.ChangeType(sValue, valueType, CultureInfo.InvariantCulture);
			}
			catch (InvalidCastException ex)
			{
				LogInvalidQueryValue(ex, userInputFilter, valueType, sValue);
			}
			catch (FormatException ex2)
			{
				LogInvalidQueryValue(ex2, userInputFilter, valueType, sValue);
			}
			catch (OverflowException ex3)
			{
				LogInvalidQueryValue(ex3, userInputFilter, valueType, sValue);
			}
		}
		if (userInputFilter is ComparisonFilter comparisonFilter)
		{
			comparisonFilter.Value = obj;
		}
		else if (userInputFilter is EqualsFilter equalsFilter)
		{
			equalsFilter.Value = obj;
		}
		else if (userInputFilter is SortingFilter sortingFilter)
		{
			sortingFilter.Value = obj;
		}
		else if (userInputFilter is LimitFilter limitFilter)
		{
			uint result2 = 0u;
			if (uint.TryParse(sValue, out result2))
			{
				limitFilter.Value = result2;
			}
		}
		else if (userInputFilter is PageNumberFilter pageNumberFilter)
		{
			uint result3 = 0u;
			if (uint.TryParse(sValue, out result3))
			{
				pageNumberFilter.Value = result3;
			}
		}
	}

	private void LogInvalidFieldValue(Exception ex, Type typeField, string sFieldValue, string sFieldName)
	{
		ULS.SendTraceTag(1668231478u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Unable to convert field value '" + sFieldValue + "' to type '" + typeField.FullName + "' for the entity with EntityNamespace '" + EntityNamespace + "' EntityName '" + EntityName + "'." + ((ex == null) ? "" : (" Exception was: " + ex.ToString())));
		string error = SPResource.GetString("InvalidFieldValueOrTypeMismatch", sFieldName, typeField.FullName, EntityName, EntityNamespace, (ex != null) ? ex.Message : string.Empty);
		BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, error);
	}

	private void LogInvalidQueryValue(Exception ex, IFilter filter, Type filterValueType, string filterValue)
	{
		ULS.SendTraceTag(960061750u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Unable to convert query value '" + filterValue + "' to type '" + filterValueType.FullName + "' for the '" + filter.FilterDescriptor.Name + "' filter of the entity with EntityNamespace '" + EntityNamespace + "' EntityName '" + EntityName + "'." + ((ex == null) ? "" : (" Exception was: " + ex.ToString())));
		string error = SPResource.GetString("InvalidFilterValue", filter.FilterDescriptor.Name, filterValueType.FullName, EntityName, EntityNamespace, (ex != null) ? ex.Message : string.Empty);
		BdcClientUtil.LogBcsErrorToUsageProvider(Entity.Catalog, error);
	}

	private void FillBusinessDataForeignKeyFields(SPBusinessDataField bdil, IFieldValueDictionary dictFields, IDictionary dictValues, bool fForCreate)
	{
		ULS.SendTraceTag(1718760310u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Setting the foreign key fields for a BDIL '{0}'.", bdil.InternalName);
		string text = (string)dictValues[bdil.RelatedField];
		object[] array = null;
		IView view = (fForCreate ? m_viewCreator : m_viewUpdater);
		if (!string.IsNullOrEmpty(text))
		{
			array = Microsoft.SharePoint.BusinessData.Infrastructure.EntityInstanceIdEncoder.DecodeEntityInstanceId(text);
		}
		List<AssociationFieldInfo.ForeignKeyFieldInfo> foreignKeyFields = bdil.AssociationInfo.ForeignKeyFields;
		SPWeb parentWeb = bdil.ParentList.ParentWeb;
		foreach (AssociationFieldInfo.ForeignKeyFieldInfo item in foreignKeyFields)
		{
			IField localEntityField = item.LocalEntityField;
			string bdcfldnm = SPExternalList.ComputeBdcFieldNameFromSPFieldName(parentWeb, localEntityField.Name);
			object obj = null;
			if (array != null)
			{
				obj = array[item.ForeignEntityIdentifierIndex];
			}
			ULS.SendTraceTag(1718760311u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Setting the foreign key field '{0}' to value '{1}'.", localEntityField.Name, (obj == null) ? "(null)" : obj.ToString());
			FillOneFieldValue(bdil, view, bdcfldnm, obj, dictFields);
		}
	}

	private static bool IsDateTimeType(Type typeCandidate)
	{
		if (!(typeCandidate == typeof(DateTime)))
		{
			return typeCandidate == typeof(DateTime?);
		}
		return true;
	}

	private bool ImpersonatingRemoteUser()
	{
		WindowsIdentity current = WindowsIdentity.GetCurrent(ifImpersonating: true);
		return current != null && !SPSecurity.ImpersonatingSelf;
	}
}
