using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Utilities;

internal abstract class ExchangeUrlCacheManager : IDisposable
{
	private class DisabledExchangeUrlCacheManager : ExchangeUrlCacheManager
	{
		internal override bool IsCacheEnabled => false;

		internal override bool CacheEwsUrl(string emailAddress, string ewsUrl)
		{
			ULS.SendTraceTag(6890439u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Monitorable, "EWS URL cache is disabled.  This function is a no-op.");
			return false;
		}

		internal override string GetEwsUrl(string emailAddress)
		{
			ULS.SendTraceTag(6890440u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Monitorable, "EWS URL cache is disabled.  This function is a no-op.");
			return null;
		}

		protected override void Dispose(bool disposing)
		{
		}
	}

	private class TenantExchangeUrlCacheManager : ExchangeUrlCacheManager
	{
		private ExchangeUrlCacheListAccessor m_ListAccessor;

		internal override bool IsCacheEnabled => ExchangeUrlsList != null;

		private SPList ExchangeUrlsList
		{
			get
			{
				if (m_ListAccessor == null)
				{
					return null;
				}
				return m_ListAccessor.ExchangeUrlsList;
			}
		}

		private string EmailAddressFieldInternalName
		{
			get
			{
				if (m_ListAccessor == null)
				{
					return null;
				}
				return m_ListAccessor.EmailAddressFieldInternalName;
			}
		}

		public TenantExchangeUrlCacheManager(Guid siteSubscriptionId)
		{
			m_ListAccessor = ExchangeUrlCacheListAccessor.GetExchangeUrlCacheListAccessor(siteSubscriptionId);
		}

		internal override bool CacheEwsUrl(string emailAddress, string ewsUrl)
		{
			emailAddress = emailAddress.ToUpperInvariant();
			bool result = false;
			string name = string.Format(CultureInfo.InvariantCulture, "TenantExchangeUrlCacheManager.CacheEwsUrl: Caching EWS URL '{0}' for email address '{1}'", new object[2] { ewsUrl, emailAddress });
			using (new SPMonitoredScope(name, TraceSeverity.High, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
			{
				using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("TenantExchangeUrlCacheManager.CacheEwsUrl", TaggingUtilities.ReserveTag(6890441u), TaggingUtilities.ReserveTag(6890442u), TaggingUtilities.ReserveTag(6890443u));
				try
				{
					if (ExchangeUrlsList == null)
					{
						string text = "Backing list does not exist.  Will not cache EWS URL.";
						ULS.SendTraceTag(6890444u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Monitorable, text);
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6890445u), text);
					}
					else
					{
						bool allowUnsafeUpdates = ExchangeUrlsList.ParentWeb.AllowUnsafeUpdates;
						try
						{
							ExchangeUrlsList.ParentWeb.AllowUnsafeUpdates = true;
							using (new SPMonitoredScope("TenantExchangeUrlCacheManager.CacheEwsUrl: Writing cached item.", TraceSeverity.High, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
							{
								using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.ViewListItems | SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.Open))
								{
									SPListItem sPListItem = FetchExchangeUrlsListItem(emailAddress);
									if (sPListItem == null)
									{
										ULS.SendTraceTag(6890446u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Verbose, "No list item matching this email address.  Creating a new item.");
										sPListItem = ExchangeUrlsList.AddItem();
										ExchangeUrlsCleanupHelper.QueueCleanUpListWorkItemIfNeeded(ExchangeUrlsList);
									}
									sPListItem["EmailAddress"] = emailAddress;
									sPListItem["EwsUrl"] = ewsUrl;
									sPListItem.Update();
								}
								ULS.SendTraceTag(6890447u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Verbose, "Successfully cached EWS URL");
								sPReliabilityMonitor.Success();
								result = true;
							}
						}
						finally
						{
							ExchangeUrlsList.ParentWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
						}
					}
				}
				catch (Exception ex)
				{
					string text2 = "Failed to cache EWS URL";
					ULS.SendExceptionTag(6890448u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ex, text2);
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6890449u), text2);
				}
			}
			return result;
		}

		internal override string GetEwsUrl(string emailAddress)
		{
			emailAddress = emailAddress.ToUpperInvariant();
			string text = null;
			using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("TenantExchangeUrlCacheManager.GetEwsUrl", TaggingUtilities.ReserveTag(6890450u), TaggingUtilities.ReserveTag(6890451u), TaggingUtilities.ReserveTag(6890452u)))
			{
				try
				{
					using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.ViewListItems | SPBasePermissions.Open))
					{
						SPListItem sPListItem = FetchExchangeUrlsListItem(emailAddress);
						if (sPListItem == null)
						{
							ULS.SendTraceTag(6890453u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Verbose, "List item is null.  Will result in a cache miss.");
						}
						else
						{
							string text2 = sPListItem["EwsUrl"] as string;
							if (!string.IsNullOrEmpty(text2))
							{
								SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue(text2);
								if (sPFieldUrlValue != null)
								{
									text = sPFieldUrlValue.Url;
								}
							}
						}
					}
					sPReliabilityMonitor.Success();
				}
				catch (Exception ex)
				{
					string text3 = "Failed to get EWS URL";
					ULS.SendExceptionTag(6890454u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ex, text3);
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6890455u), text3);
				}
			}
			if (text == null)
			{
				ULS.SendTraceTag(6890456u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Monitorable, "Cache miss for email address '{0}'", emailAddress);
			}
			else
			{
				ULS.SendTraceTag(6890457u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Monitorable, "Returning URL '{0}' for email address '{1}'", emailAddress, text);
			}
			return text;
		}

		protected override void Dispose(bool disposing)
		{
			if (disposing && m_ListAccessor != null)
			{
				m_ListAccessor.Dispose();
				m_ListAccessor = null;
			}
		}

		private SPListItem FetchExchangeUrlsListItem(string emailAddress)
		{
			SPListItem result = null;
			string name = string.Format(CultureInfo.InvariantCulture, "TenantExchangeUrlCacheManager.FetchExchangeUrlsListItem: Looking up the following email address in the cache: {0}", new object[1] { emailAddress });
			using (new SPMonitoredScope(name, TraceSeverity.High, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
			{
				if (ExchangeUrlsList == null)
				{
					string output = "Backing list does not exist.  Will not retrieve EWS URL from cache.";
					ULS.SendTraceTag(6890458u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Monitorable, output);
				}
				else
				{
					SPQuery sPQuery = new SPQuery();
					string text = SPEncode.HtmlEncode(emailAddress);
					sPQuery.Query = string.Format(CultureInfo.InvariantCulture, "\r\n<Where>\r\n<Eq>\r\n    <FieldRef Name='{0}' />\r\n    <Value Type='Text'>{1}</Value>\r\n</Eq>\r\n</Where>\r\n<OrderBy UseIndexForOrderBy='TRUE' Override='TRUE' />\r\n", new object[2] { EmailAddressFieldInternalName, text });
					sPQuery.ViewFields = string.Format(CultureInfo.InvariantCulture, "\r\n<FieldRef Name='{0}' />\r\n", new object[1] { EmailAddressFieldInternalName });
					sPQuery.RowLimit = 2u;
					SPListItemCollection items = ExchangeUrlsList.GetItems(sPQuery);
					if (items.Count > 0)
					{
						result = items[0];
						if (items.Count > 1)
						{
							ULS.SendTraceTag(6890459u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Unexpected, "List item query returned more than one item.  Returning the first one.");
						}
					}
				}
			}
			return result;
		}
	}

	private abstract class ExchangeUrlCacheListAccessor : IDisposable
	{
		private sealed class TenantStoreListAccessor : ExchangeUrlCacheListAccessor
		{
			private Guid m_SiteSubscriptionId;

			private SPTenantStore m_TenantStore;

			internal TenantStoreListAccessor(Guid siteSubscriptionId)
			{
				m_SiteSubscriptionId = siteSubscriptionId;
			}

			protected override void InitializeListAccessor()
			{
				m_TenantStore = GetTenantStore(m_SiteSubscriptionId);
			}

			protected override SPList TryAddList(string listName, string listDescription)
			{
				SPList sPList = null;
				if (m_TenantStore != null)
				{
					sPList = m_TenantStore.AddGenericList(listName, listDescription);
					if (sPList != null)
					{
						ConfigureListFields(sPList);
					}
				}
				return sPList;
			}

			protected override SPList TryGetList(string listName)
			{
				SPList result = null;
				if (m_TenantStore != null)
				{
					result = m_TenantStore.TryGetList(listName);
				}
				return result;
			}

			protected override void Dispose(bool disposing)
			{
				if (disposing && m_TenantStore != null)
				{
					m_TenantStore.Dispose();
					m_TenantStore = null;
				}
			}

			private static SPTenantStore GetTenantStore(Guid siteSubscriptionId)
			{
				SPTenantStore result = null;
				ULS.SendTraceTag(6890466u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Verbose, "Instantiating SPTenantStore for site subscription '{0}'", siteSubscriptionId);
				try
				{
					using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.Open))
					{
						result = SPTenantStore.LoadFromSiteSubscriptionId(siteSubscriptionId);
					}
				}
				catch (FileNotFoundException ex)
				{
					ULS.SendExceptionTag(6890467u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ex, "Site subscription '{0}' has no fundamental site so tenant store cannot be loaded.", siteSubscriptionId);
				}
				catch (Exception ex2)
				{
					ULS.SendExceptionTag(6890496u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ex2, "Failure loading the tenant store for site subscription '{0}'.", siteSubscriptionId);
				}
				return result;
			}
		}

		private bool m_IsInitialized;

		private bool m_IsDisposed;

		private SPList m_ExchangeUrlsList;

		private string m_EmailAddressFieldInternalName;

		internal SPList ExchangeUrlsList
		{
			get
			{
				if (!m_IsInitialized && !m_IsDisposed)
				{
					Initialize();
				}
				return m_ExchangeUrlsList;
			}
		}

		internal string EmailAddressFieldInternalName
		{
			get
			{
				if (!m_IsInitialized && !m_IsDisposed)
				{
					Initialize();
				}
				return m_EmailAddressFieldInternalName;
			}
		}

		public static ExchangeUrlCacheListAccessor GetExchangeUrlCacheListAccessor(Guid siteSubscriptionId)
		{
			if (siteSubscriptionId == Guid.Empty)
			{
				throw new ArgumentNullException("siteSubscriptionId");
			}
			return new TenantStoreListAccessor(siteSubscriptionId);
		}

		protected abstract void InitializeListAccessor();

		protected abstract SPList TryAddList(string listName, string listDescription);

		protected abstract SPList TryGetList(string listName);

		protected abstract void Dispose(bool disposing);

		public void Dispose()
		{
			m_IsDisposed = true;
			Dispose(disposing: true);
			GC.SuppressFinalize(this);
		}

		private static void ConfigureListFields(SPList list)
		{
			EnsureField(list.Fields, "EmailAddress", SPFieldType.Text, required: true);
			EnsureField(list.Fields, "EwsUrl", SPFieldType.URL, required: true);
			EnsureUniqueIndexedColumn(list, "EmailAddress");
			list.Update();
		}

		private static bool EnsureField(SPFieldCollection fields, string name, SPFieldType type, bool required)
		{
			bool result = false;
			if (!fields.ContainsField(name))
			{
				ULS.SendTraceTag(6890460u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Adding field '{0}' of type '{1}' and required '{2}'.", name, type, required.ToString(CultureInfo.InvariantCulture));
				fields.Add(name, type, required);
				result = true;
			}
			return result;
		}

		private static bool EnsureUniqueIndexedColumn(SPList list, string fieldName)
		{
			bool flag = false;
			SPField sPField = list.Fields[fieldName];
			if (!sPField.EnforceUniqueValues)
			{
				sPField.EnforceUniqueValues = true;
				flag = true;
			}
			if (!sPField.Indexed)
			{
				sPField.Indexed = true;
				flag = true;
			}
			if (flag)
			{
				sPField.Update();
			}
			return flag;
		}

		private void Initialize()
		{
			m_IsInitialized = true;
			using (new SPMonitoredScope("ExchangeUrlCacheListAccessor.Initialize", TraceSeverity.High, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
			{
				using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("ExchangeUrlCacheListAccessor.Initialize", TaggingUtilities.ReserveTag(6890461u), TaggingUtilities.ReserveTag(6890462u), TaggingUtilities.ReserveTag(6890463u));
				try
				{
					InitializeListAccessor();
					using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.ViewListItems | SPBasePermissions.Open))
					{
						m_ExchangeUrlsList = TryGetList("ExchangeUrls");
					}
					if (m_ExchangeUrlsList == null)
					{
						using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.FullMask))
						{
							m_ExchangeUrlsList = TryAddList("ExchangeUrls", "Stores the Exchange URL's of each user in a subscription");
						}
					}
					if (m_ExchangeUrlsList == null)
					{
						using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.ViewListItems | SPBasePermissions.Open))
						{
							m_ExchangeUrlsList = TryGetList("ExchangeUrls");
						}
					}
					if (m_ExchangeUrlsList != null)
					{
						using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.FullMask))
						{
							SPField sPField = m_ExchangeUrlsList.Fields["EmailAddress"];
							m_EmailAddressFieldInternalName = sPField.InternalName;
						}
					}
				}
				catch (Exception ex)
				{
					ULS.SendExceptionTag(6890464u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ex, "Exception caught while finding or creating list.");
					m_ExchangeUrlsList = null;
					m_EmailAddressFieldInternalName = null;
				}
				if (m_ExchangeUrlsList == null)
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6890465u), "Unable to find or create list.");
				}
				else
				{
					sPReliabilityMonitor.Success();
				}
			}
		}
	}

	internal static class ExchangeUrlsCleanupHelper
	{
		private class ExchangeUrlsCleanupState
		{
			internal readonly string WebUrl;

			internal readonly Guid ListId;

			internal ExchangeUrlsCleanupState(string webUrl, Guid listId)
			{
				WebUrl = webUrl;
				ListId = listId;
			}
		}

		internal static void QueueCleanUpListWorkItemIfNeeded(SPList exchangeUrlsList)
		{
			if (exchangeUrlsList != null)
			{
				SPSite site = exchangeUrlsList.ParentWeb.Site;
				uint maxItemsPerThrottledOperation = site.WebApplication.MaxItemsPerThrottledOperation;
				if (exchangeUrlsList.ItemCount > checked((int)(0.9 * (double)maxItemsPerThrottledOperation)))
				{
					ExchangeUrlsCleanupState state = new ExchangeUrlsCleanupState(exchangeUrlsList.ParentWeb.Url, exchangeUrlsList.ID);
					SPThreadPool.QueueUserWorkItemWithUserToken(CleanUpListIfNeeded, state, site.UserToken);
				}
			}
		}

		private static void CleanUpListIfNeeded(object objInfo)
		{
			checked
			{
				using (new SPTaskUsageMonitoredScope(null, "ExchangeUrlsCleanupHelper List Clean Up Scope"))
				{
					ExchangeUrlsCleanupState exchangeUrlsCleanupState = (ExchangeUrlsCleanupState)objInfo;
					using SPSite sPSite = new SPSite(exchangeUrlsCleanupState.WebUrl);
					using SPWeb sPWeb = sPSite.OpenWeb();
					using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.FullMask))
					{
						SPList sPList = sPWeb.Lists[exchangeUrlsCleanupState.ListId];
						uint maxItemsPerThrottledOperation = sPSite.WebApplication.MaxItemsPerThrottledOperation;
						uint num = 0u;
						try
						{
							num = Convert.ToUInt32((double)sPList.ItemCount - 0.7 * (double)maxItemsPerThrottledOperation);
						}
						catch (OverflowException ex)
						{
							ULS.SendTraceTag(6890499u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.High, "ExchangeUrlsCleanupHelper::CleanUpListIfNeeded Overflow exception when trying to find items to delete from list. Message was: " + ex.Message);
						}
						if (num == 0)
						{
							return;
						}
						ULS.SendTraceTag(6890500u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Monitorable, "ExchangeUrlsCleanupHelper::CleanUpListIfNeeded List clean up started. Trying to delete {0} old items (atmost {1} items at a time.)", num, maxItemsPerThrottledOperation);
						while (num != 0)
						{
							SPQuery sPQuery = new SPQuery();
							uint num2 = (sPQuery.RowLimit = Math.Min(maxItemsPerThrottledOperation, num));
							num -= num2;
							string internalName = sPList.Fields[SPBuiltInFieldId.ID].InternalName;
							sPQuery.ViewFields = string.Format(CultureInfo.InvariantCulture, "\r\n<FieldRef Name='{0}' />\r\n", new object[1] { internalName });
							sPQuery.ViewFieldsOnly = true;
							sPQuery.Query = string.Format(CultureInfo.InvariantCulture, "\r\n<Where>\r\n<Gt>\r\n    <FieldRef Name='{0}' />\r\n    <Value Type='Counter'>0</Value>\r\n</Gt>\r\n</Where>\r\n<OrderBy>\r\n    <FieldRef Name='{0}' Ascending='TRUE' />\r\n</OrderBy>\r\n", new object[1] { internalName });
							SPListItemCollection sPListItemCollection = null;
							int num4 = 0;
							try
							{
								sPListItemCollection = sPList.GetItems(sPQuery);
								int count = sPListItemCollection.Count;
								int[] array = new int[count];
								for (int i = 0; i < count; i++)
								{
									SPListItem sPListItem = sPListItemCollection[i];
									array[i] = sPListItem.ID;
								}
								for (int j = 0; j < count; j++)
								{
									SPListItem itemByIdSelectedFields = sPList.GetItemByIdSelectedFields(array[j]);
									itemByIdSelectedFields.Delete();
									num4++;
								}
								sPList.Update();
							}
							catch (SPException ex2)
							{
								ULS.SendTraceTag(6890501u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.High, "ExchangeUrlsCleanupHelper::CleanUpListIfNeeded Exception while cleaning up list. {0}", ex2.Message);
							}
							ULS.SendTraceTag(6890502u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.High, "ExchangeUrlsCleanupHelper::CleanUpListIfNeeded List cleaned up. Deleted {0} old items.", num4);
						}
						ULS.SendTraceTag(6890503u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Monitorable, "ExchangeUrlsCleanupHelper::CleanUpListIfNeeded List clean up finished.)", num, maxItemsPerThrottledOperation);
					}
				}
			}
		}
	}

	private const string ExchangeUrlsListName = "ExchangeUrls";

	private const string ExchangeUrlsListDescription = "Stores the Exchange URL's of each user in a subscription";

	private const string ExchangeUrlsQueryFormat = "\r\n<Where>\r\n<Eq>\r\n    <FieldRef Name='{0}' />\r\n    <Value Type='Text'>{1}</Value>\r\n</Eq>\r\n</Where>\r\n<OrderBy UseIndexForOrderBy='TRUE' Override='TRUE' />\r\n";

	private const string ExchangeUrlsQueryViewFieldsFormat = "\r\n<FieldRef Name='{0}' />\r\n";

	private const string ExchangeUrlsCleanupQueryFormat = "\r\n<Where>\r\n<Gt>\r\n    <FieldRef Name='{0}' />\r\n    <Value Type='Counter'>0</Value>\r\n</Gt>\r\n</Where>\r\n<OrderBy>\r\n    <FieldRef Name='{0}' Ascending='TRUE' />\r\n</OrderBy>\r\n";

	private const string ExchangeUrlsCleanupQueryViewFieldsFormat = "\r\n<FieldRef Name='{0}' />\r\n";

	private const string EmailAddressFieldName = "EmailAddress";

	private const string EwsUrlFieldName = "EwsUrl";

	internal abstract bool IsCacheEnabled { get; }

	internal static ExchangeUrlCacheManager GetExchangeUrlCacheManager(Guid siteSubscriptionId)
	{
		if (!IsEwsUrlCacheEnabled())
		{
			ULS.SendTraceTag(6890437u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Monitorable, "EWS URL cache is disabled.  Return a dummy cache manager.");
			return new DisabledExchangeUrlCacheManager();
		}
		return new TenantExchangeUrlCacheManager(siteSubscriptionId);
	}

	internal abstract bool CacheEwsUrl(string emailAddress, string ewsUrl);

	internal abstract string GetEwsUrl(string emailAddress);

	protected abstract void Dispose(bool disposing);

	public void Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}

	private static bool IsEwsUrlCacheEnabled()
	{
		bool flag = SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.EwsUrlCache);
		if (!flag)
		{
			VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
			if (globalSnapshot != null)
			{
				IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.EwsUrlCache, new KeyValuePair<string, string>[0]);
				if (expFeature != null)
				{
					flag = expFeature.Enabled;
				}
			}
		}
		if (flag)
		{
			ULS.SendTraceTag(6890438u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Monitorable, "ExchangeUrlCacheManager.IsEwsUrlCacheEnabled: Returning true - the EwsUrlCache flight is enabled.");
		}
		return flag;
	}
}
