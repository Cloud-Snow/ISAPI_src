using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Social;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedStore", ServerTypeId = "161DC7A0-CFDF-413D-B2D4-F046A70F96E6")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class SPMicrofeedStore : IDisposable
{
	internal enum SPMicrofeedStoreOperationType
	{
		Create,
		Update,
		Delete,
		Read
	}

	private class SPMicrofeedStoreOperation
	{
		public SPMicrofeedStoreOperationType OperationType { get; set; }

		public Microsoft.Office.Server.Microfeed.SPMicrofeedData Data { get; set; }

		public string TargetIdentifier => Data.TargetIdentifier;

		public bool UseSystemUpdate { get; set; }
	}

	internal class ElevationContext : IDisposable
	{
		private Microsoft.Office.Server.Microfeed.SPMicrofeedStore m_store;

		private bool m_oldState;

		public ElevationContext(Microsoft.Office.Server.Microfeed.SPMicrofeedStore store, bool elevate)
		{
			m_store = store;
			m_oldState = m_store.m_forceElevated;
			m_store.m_forceElevated = elevate;
		}

		public void Dispose()
		{
			m_store.m_forceElevated = m_oldState;
		}
	}

	private class SPMicrofeedStoreProxy : Microsoft.Office.Server.UserProfiles.IClientAppInterface
	{
		private Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContextBase m_context;

		private ClientContext m_clientContext;

		private MicrofeedStore m_store;

		public ClientContext ClientContext
		{
			get
			{
				if (m_context == null)
				{
					throw new InvalidOperationException();
				}
				if (m_clientContext == null)
				{
					m_clientContext = m_context.ClientContext;
				}
				return m_clientContext;
			}
		}

		public MicrofeedStore Store
		{
			get
			{
				if (m_store == null)
				{
					m_store = new MicrofeedStore(ClientContext);
				}
				return m_store;
			}
		}

		public void SetContext(Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContextBase context)
		{
			m_context = context;
		}

		internal T Invoke<T>(Func<MicrofeedStore, T> fn)
		{
			ClientContext.Load(Store);
			T result = fn(Store);
			if (ClientContext.HasPendingRequest)
			{
				ClientContext.ExecuteQuery();
			}
			return result;
		}

		internal void Invoke(Action<MicrofeedStore> fn)
		{
			Invoke(delegate(MicrofeedStore store)
			{
				fn(store);
				return true;
			});
		}

		internal void IncrementUnreadAtMentionCount(string accountName)
		{
			Invoke(delegate(MicrofeedStore store)
			{
				store.IncrementUnreadAtMentionCount(accountName);
			});
		}

		internal void SetPostLikeStatus(string accountName, string postId, bool like)
		{
			Invoke(delegate(MicrofeedStore store)
			{
				store.SetPostLikeStatus(accountName, postId, like);
			});
		}

		internal string GetSocialProperties(string accountName)
		{
			ClientResult<string> clientResult = Invoke((MicrofeedStore store) => store.GetSocialProperties(accountName));
			return clientResult.Value;
		}
	}

	internal const string SpsContentTypeId = "ContentTypeId";

	internal const string SpsContentTypeValueForFeedFolders = "0x0120";

	internal const string FieldTitle = "Title";

	internal const string SpsMicroblogContentId_Post = "0x01FD4FB0210AB50249908EAA47E6BD3CFE8B";

	internal const string SpsMicroblogContentId_Reply = "0x01FD59A0DF25F1E14AB882D2C87D4874CF84";

	internal const string SpsMicroblogContentId_Ref = "0x01FDEEA0DA0A1DAF47EBBBB48143A3893553";

	private const bool DefaultAsynchronousSetting = false;

	private const int MySitePersonalSiteWebTemplateID = 21;

	private const string ThreadContextListGuidMappingKey = "THREADCONTEXT_SPMicrofeedStore_PublishedFeedListGuidMapping";

	private Microsoft.Office.Server.Microfeed.ArrayDictionary<string, SPMicrofeedStoreOperation> m_data;

	private Microsoft.Office.Server.UserProfiles.SPSocialWebCache m_webCache;

	private bool m_hasPendingOperations;

	private bool m_executeAuxiliaryPostsAsynchronously;

	private SPMFPDManager m_pdMgr;

	private bool m_forceElevated;

	internal Microsoft.Office.Server.UserProfiles.SPSocialWebCache WebCache
	{
		get
		{
			return m_webCache;
		}
		set
		{
			m_webCache = value;
		}
	}

	private static Dictionary<string, Guid> s_publishedFeedListGuidMapping
	{
		get
		{
			Dictionary<string, Guid> dictionary = SPThreadContext.Get("THREADCONTEXT_SPMicrofeedStore_PublishedFeedListGuidMapping") as Dictionary<string, Guid>;
			if (dictionary == null)
			{
				dictionary = new Dictionary<string, Guid>();
				SPThreadContext.Set("THREADCONTEXT_SPMicrofeedStore_PublishedFeedListGuidMapping", dictionary);
			}
			return dictionary;
		}
	}

	private SPMFPDManager SPMFMgr
	{
		get
		{
			if (m_pdMgr == null)
			{
				m_pdMgr = new SPMFPDManager();
			}
			return m_pdMgr;
		}
	}

	public static Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper GetWrapper()
	{
		return new Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper();
	}

	public IDisposable ForceElevationContext(bool elevate)
	{
		return new ElevationContext(this, elevate);
	}

	private static SPWeb GetWebByStoreIdentifier(Microsoft.Office.Server.UserProfiles.SPSocialWebCache webCache, Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier storeIdentifier, bool elevated, bool validateFormDigest)
	{
		if (storeIdentifier.WebUri != null)
		{
			return webCache.GetWeb(storeIdentifier.WebUri.ToString(), elevated, validateFormDigest);
		}
		return webCache.GetWeb(storeIdentifier.SiteId, storeIdentifier.WebId, elevated, validateFormDigest);
	}

	internal static bool IsTargetLocal(Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier storeIdentifier, bool doNotAutoElevate = false)
	{
		bool flag = true;
		using (Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = GetWrapper())
		{
			SPWeb sPWeb = null;
			try
			{
				sPWeb = GetWebByStoreIdentifier(sPMicrofeedStoreContextWrapper.Store.WebCache, storeIdentifier, !doNotAutoElevate, validateFormDigest: false);
				if (storeIdentifier.WebUri != null)
				{
					SPList publishedList = GetPublishedList(storeIdentifier.WebUri.ToString(), sPWeb);
					flag = publishedList != null;
				}
				else
				{
					flag = sPWeb.Exists;
				}
			}
			catch (Exception ex)
			{
				flag = Microsoft.Office.Server.UserProfiles.SPS2SAppUtility.IsExceptionForLocalResource(storeIdentifier.WebUri, ex);
			}
		}
		ULS.SendTraceTag(2422663u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.IsTargetLocal returning {0}", flag);
		return flag;
	}

	internal static bool IsAuxiliaryItem(Microsoft.Office.Server.Microfeed.SPMicrofeedData data)
	{
		bool result = (((data.ItemType & MicroBlogType.RefPosts) != MicroBlogType.None) ? true : false);
		ULS.SendTraceTag(1902092u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedStore.IsAuxiliaryItem({0}) : IsAuxiliary: {1}", data.TargetIdentifier, result.ToString());
		return result;
	}

	private bool NeedsElevation(bool isWrite, bool privateData)
	{
		bool flag = false;
		bool flag2 = true;
		if (m_forceElevated || privateData)
		{
			flag = true;
		}
		if (isWrite)
		{
			flag = flag || flag2;
		}
		ULS.SendTraceTag(1902093u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedStore.NeedsElevation() : Requires elevation:{0}; Private:{1}; IsUpdate:{2};", flag, privateData, isWrite);
		return flag;
	}

	[ClientCallable]
	public SPMicrofeedStore()
		: this(isTrusted: false)
	{
	}

	internal SPMicrofeedStore(bool isTrusted)
	{
		if (!isTrusted && (!Microsoft.Office.Server.UserProfiles.SPS2SAppContext.IsOAuthRequest || !Microsoft.Office.Server.UserProfiles.SPSocialPermissionProvider.VerifyPrivateAPIAccess()))
		{
			throw new UnauthorizedAccessException();
		}
		m_webCache = new Microsoft.Office.Server.UserProfiles.SPSocialWebCache();
		m_data = new Microsoft.Office.Server.Microfeed.ArrayDictionary<string, SPMicrofeedStoreOperation>();
		m_hasPendingOperations = false;
		m_executeAuxiliaryPostsAsynchronously = false;
	}

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.DotNetFramework)]
	public static SPSocialFeedManager GetSocialFeedManagerForUser(string accountName)
	{
		if (SPAppRequestContext.Current == null || !SPAppRequestContext.Current.IsAppOnlyRequest || !Microsoft.Office.Server.UserProfiles.SPSocialPermissionProvider.VerifyPrivateAPIAccess())
		{
			throw new UnauthorizedAccessException();
		}
		bool isFullProfile;
		UserProfile userProfile = MBUtilities.GetUserProfile(accountName, SPServiceContext.Current, MicrofeedLookupUserProfile.ByAccountName, out isFullProfile);
		return new SPSocialFeedManager(userProfile);
	}

	[ClientCallable]
	public void AddData(string name, byte[] data)
	{
		using (new SPMonitoredScope("SPMicrofeedStore.AddData: " + name))
		{
			SPThreadContext.Set("SPMicrofeedStore;#" + name, data);
		}
	}

	[ClientCallable]
	public void AddDataAsStream(string name, Stream data)
	{
		using (new SPMonitoredScope("SPMicrofeedStore.AddDataAsStream: " + name))
		{
			using MemoryStream memoryStream = new MemoryStream();
			data.CopyTo(memoryStream);
			SPThreadContext.Set("SPMicrofeedStore;#" + name, memoryStream.ToArray());
		}
	}

	public static byte[] GetData(string name)
	{
		using (new SPMonitoredScope("SPMicrofeedStore.GetData: " + name))
		{
			object obj = SPThreadContext.Get("SPMicrofeedStore;#" + name);
			return obj as byte[];
		}
	}

	[ClientCallable]
	public Microsoft.Office.Server.Microfeed.SPMicrofeedData GetItem(string storeIdentifier)
	{
		return GetItem(Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier.FromStoreIdentifier(storeIdentifier), forUpdate: true);
	}

	internal Microsoft.Office.Server.Microfeed.SPMicrofeedData GetItem(Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier storeIdentifier, bool forUpdate)
	{
		using (new SPMonitoredScope("SPMicrofeedStore.GetItem: " + storeIdentifier.ToString()))
		{
			Microsoft.Office.Server.Microfeed.SPMicrofeedData sPMicrofeedData = new Microsoft.Office.Server.Microfeed.SPMicrofeedData(this);
			sPMicrofeedData.TargetIdentifier = storeIdentifier.ToString();
			Microsoft.Office.Server.Microfeed.SPMicrofeedData sPMicrofeedData2 = sPMicrofeedData;
			EnsureListItem(sPMicrofeedData2, updateData: true, forUpdate, forUpdate ? SPMicrofeedStoreOperationType.Update : SPMicrofeedStoreOperationType.Read);
			return sPMicrofeedData2;
		}
	}

	[ClientCallable]
	public Microsoft.Office.Server.Microfeed.SPMicrofeedData NewItem(string storeIdentifier)
	{
		return NewItem(Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier.FromStoreIdentifier(storeIdentifier));
	}

	public Microsoft.Office.Server.Microfeed.SPMicrofeedData NewItem(Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier storeIdentifier)
	{
		using (new SPMonitoredScope("SPMicrofeedStore.NewItem: " + storeIdentifier))
		{
			Microsoft.Office.Server.Microfeed.SPMicrofeedData sPMicrofeedData = new Microsoft.Office.Server.Microfeed.SPMicrofeedData(this);
			sPMicrofeedData.NewPost = true;
			sPMicrofeedData.StoreIdentifier = storeIdentifier;
			return sPMicrofeedData;
		}
	}

	internal static SPList GetPublishedList(string webUrl, SPWeb web)
	{
		using (new MBUtilities.SPSecCatchAccessDeniedException())
		{
			if (s_publishedFeedListGuidMapping.TryGetValue(webUrl, out var value) && value != Guid.Empty)
			{
				return web.Lists[value];
			}
			string strUrl = UrlUtility.EnsureNoTrailingSlash(webUrl) + "/Lists/PublishedFeed";
			SPList list = web.GetList(strUrl);
			s_publishedFeedListGuidMapping.Add(webUrl, list.ID);
			return list;
		}
	}

	internal SPList GetPublishedList(string webUrl, bool elevated)
	{
		SPWeb web = m_webCache.GetWeb(webUrl, elevated);
		return GetPublishedList(webUrl, web);
	}

	internal bool CanUserAccessStore(string webUrl, SPBasePermissions permissions)
	{
		SPList publishedList = GetPublishedList(webUrl, elevated: false);
		return publishedList.DoesUserHavePermissions(permissions);
	}

	[ClientCallable]
	public Microsoft.Office.Server.Microfeed.SPMicrofeedDataCollection Query(string storeIdentifier, Microsoft.Office.Server.Microfeed.SPMicrofeedDataQuery query)
	{
		return Query(Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier.FromStoreIdentifier(storeIdentifier), query);
	}

	public Microsoft.Office.Server.Microfeed.SPMicrofeedDataCollection Query(Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier storeIdentifier, Microsoft.Office.Server.Microfeed.SPMicrofeedDataQuery query, bool appOnly = false)
	{
		using (new SPMonitoredScope("SPMicrofeedStore.Query: " + storeIdentifier))
		{
			bool flag = NeedsElevation(isWrite: false, query.IncludePrivateData);
			Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = new Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext(storeIdentifier);
			sPS2SSocialAppExecutionContext.IsAppOnly = appOnly;
			sPS2SSocialAppExecutionContext.DoNotAutoElevate = !flag;
			using Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext2 = sPS2SSocialAppExecutionContext;
			Microsoft.Office.Server.Microfeed.SPMicrofeedDataCollection sPMicrofeedDataCollection = new Microsoft.Office.Server.Microfeed.SPMicrofeedDataCollection();
			if (sPS2SSocialAppExecutionContext2.IsLocal)
			{
				SPWeb webByStoreIdentifier = GetWebByStoreIdentifier(m_webCache, storeIdentifier, flag, validateFormDigest: false);
				string webUrl = (storeIdentifier.WebUri ?? new Uri(webByStoreIdentifier.Url)).ToString();
				using (new MBUtilities.SPSecCatchAccessDeniedException())
				{
					SPList publishedList = GetPublishedList(webUrl, webByStoreIdentifier);
					SPQuery sPQuery = new SPQuery();
					sPQuery.Query = query.Query;
					sPQuery.RowLimit = query.ItemLimit;
					sPQuery.ViewFields = MBUtilities.GetViewXmlForFieldList(query.ViewFields);
					sPQuery.ViewFieldsOnly = query.ViewFieldsOnly;
					sPQuery.ExpandUserField = true;
					sPQuery.DatesInUtc = true;
					sPQuery.ViewAttributes = "Scope=\"Recursive\"";
					SPListItemCollection items = publishedList.GetItems(sPQuery);
					foreach (SPListItem item in items)
					{
						Microsoft.Office.Server.Microfeed.SPMicrofeedData sPMicrofeedData = new Microsoft.Office.Server.Microfeed.SPMicrofeedData(this);
						sPMicrofeedData.UpdateFromListItem(item, query.ViewFields);
						sPMicrofeedData.TargetIdentifier = Microsoft.Office.Server.Microfeed.SPMicrofeedBWCHelper.GetTargetIdentifierForItem(storeIdentifier, (Guid)sPMicrofeedData["UniqueId"], (int)sPMicrofeedData["ID"]);
						sPMicrofeedDataCollection.Add(sPMicrofeedData);
					}
					sPMicrofeedDataCollection.LastItemDeletedDate = publishedList.LastItemDeletedDate;
					return sPMicrofeedDataCollection;
				}
			}
			MicrofeedStore microfeedStore = new MicrofeedStore(sPS2SSocialAppExecutionContext2.ClientContext);
			sPS2SSocialAppExecutionContext2.ClientContext.Load(microfeedStore);
			MicrofeedDataCollection microfeedDataCollection = microfeedStore.Query(storeIdentifier.ToString(), query.ToClient());
			sPS2SSocialAppExecutionContext2.ClientContext.Load(microfeedDataCollection);
			sPS2SSocialAppExecutionContext2.ClientContext.ExecuteQuery();
			return Microsoft.Office.Server.Microfeed.SPMicrofeedDataCollection.ToServer(this, microfeedDataCollection);
		}
	}

	internal bool HandleUpdate(Microsoft.Office.Server.Microfeed.SPMicrofeedData postData, bool systemUpdate)
	{
		using (new SPMonitoredScope("SPMicrofeedStore.HandleUpdate:" + postData.TargetIdentifier + " ; systemUpdate: " + (systemUpdate ? "yes" : "no")))
		{
			SPMicrofeedStoreOperationType sPMicrofeedStoreOperationType = ((!postData.NewPost) ? SPMicrofeedStoreOperationType.Update : SPMicrofeedStoreOperationType.Create);
			if (IsAuxiliaryItem(postData))
			{
				ULS.SendTraceTag(1902094u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.HandleUpdate : Item is auxiliary, queueing action");
				AddToWorkQueue(postData, systemUpdate, sPMicrofeedStoreOperationType);
				ExecutePendingOperationsInternal();
				return true;
			}
			ULS.SendTraceTag(1902095u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.HandleUpdate : Executing primary action synchronously.");
			LocalUpdate(postData, systemUpdate, sPMicrofeedStoreOperationType);
			return false;
		}
	}

	private void AddToWorkQueue(Microsoft.Office.Server.Microfeed.SPMicrofeedData postData, bool systemUpdate, SPMicrofeedStoreOperationType op)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier storeIdentifier = postData.StoreIdentifier;
		string key = string.Empty;
		if (storeIdentifier.AuthorityUri != null)
		{
			key = storeIdentifier.AuthorityUri.GetLeftPart(UriPartial.Authority);
		}
		m_data.Add(key, new SPMicrofeedStoreOperation
		{
			Data = postData,
			OperationType = op,
			UseSystemUpdate = systemUpdate
		});
		m_hasPendingOperations = true;
	}

	private void LocalUpdate(Microsoft.Office.Server.Microfeed.SPMicrofeedData data, bool systemUpdate, SPMicrofeedStoreOperationType opType)
	{
		using (new SPMonitoredScope("SPMicrofeedStore.LocalUpdate:" + data.TargetIdentifier + "; systemUpdate:" + systemUpdate))
		{
			if (IsTargetLocal(data.StoreIdentifier))
			{
				SPListItem sPListItem = EnsureListItem(data, updateData: false, updateList: true, opType);
				ULS.SendTraceTag(1902096u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.LocalUpdate : Writing list item fields");
				data.SetListItemFields(sPListItem);
				ULS.SendTraceTag(1902097u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.LocalUpdate : Persisting update");
				try
				{
					if (systemUpdate)
					{
						sPListItem.SystemUpdate();
					}
					else
					{
						sPListItem.Update();
					}
				}
				catch (SPException)
				{
					if (data.NewPost)
					{
						CreateFoldersIfTheyDoNotExist(data);
					}
					throw;
				}
				ULS.SendTraceTag(1902098u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.LocalUpdate : Updating from list item");
				data.UpdateFromListItem(sPListItem, Microsoft.Office.Server.Microfeed.MicrofeedConstants.FieldList_Default);
				ULS.SendTraceTag(1902099u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.LocalUpdate : Post-Processing");
				OnAfterUpdate(sPListItem, data);
				return;
			}
			ULS.SendTraceTag(1902100u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.LocalUpdate : Non-Local targets may not be updated via LocalUpdate");
			throw new NotSupportedException();
		}
	}

	internal static bool CreateSystemPostIfItDoesNotExist(Guid webId, Guid siteId, out int itemId)
	{
		SPWeb sPWeb = null;
		bool flag = true;
		bool result = false;
		try
		{
			using (SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("MicrofeedStore:CreateSystemPostIfItDoesNotExist"))
			{
				sPWeb = SPContext.Current.Web;
				if (sPWeb.ID != webId)
				{
					using SPSite sPSite = new SPSite(siteId, SPUserToken.SystemAccount);
					sPWeb = sPSite.OpenWeb(webId);
					flag = false;
				}
				SPList publishedFeedListHelper = MBUtilities.GetPublishedFeedListHelper(sPWeb);
				if (!publishedFeedListHelper.RootFolder.Properties.ContainsKey("SystemPostId"))
				{
					if (flag)
					{
						using SPSite sPSite2 = new SPSite(siteId, SPUserToken.SystemAccount);
						sPWeb = sPSite2.OpenWeb(webId);
						publishedFeedListHelper = MBUtilities.GetPublishedFeedListHelper(sPWeb);
					}
					string folderUrl = GetFolderUrl(publishedFeedListHelper.RootFolder.Url, persistToPrivateFolder: false);
					SPListItem sPListItem = publishedFeedListHelper.AddItem(folderUrl, SPFileSystemObjectType.File);
					sPListItem["Title"] = "9499A11C-5B27-4E29-9612-7471808F89F5";
					sPListItem.Update();
					itemId = sPListItem.ID;
					publishedFeedListHelper.RootFolder.Properties.Add("SystemPostId", itemId);
					publishedFeedListHelper.RootFolder.Update();
				}
				else
				{
					itemId = (int)publishedFeedListHelper.RootFolder.Properties["SystemPostId"];
				}
				SPSqlQueryCounter monitor = sPMonitoredScope.GetMonitor<SPSqlQueryCounter>();
				ULS.SendTraceTag(16873289u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "SPMicrofeedStore.CreateSystemPostIfItDoesNotExist : SQL count: {0}", monitor.TotalQueryCount);
			}
			result = true;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(16873290u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedStore.CreateSystemPostIfItDoesNotExist : Creating/Fetching the system post failed. Exception {0}", ex.ToString());
			itemId = -1;
		}
		finally
		{
			if (!flag)
			{
				sPWeb?.Dispose();
			}
		}
		return result;
	}

	internal void CreateFoldersIfTheyDoNotExist(Microsoft.Office.Server.Microfeed.SPMicrofeedData data)
	{
		ULS.SendTraceTag(2487263u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "SPMicrofeedStore.CreateFoldersIfTheyDoNotExist : Creating the post failed, so let's see if the folders are missing");
		SPWeb webByStoreIdentifier = GetWebByStoreIdentifier(m_webCache, data.StoreIdentifier, elevated: true, validateFormDigest: false);
		string webUrl = (data.StoreIdentifier.WebUri ?? new Uri(webByStoreIdentifier.Url)).ToString();
		using (new MBUtilities.SPSecCatchAccessDeniedException())
		{
			SPList publishedList = GetPublishedList(webUrl, webByStoreIdentifier);
			SPListItemCollection sPListItemCollection = QueryForPublicFolderItems(publishedList);
			if (sPListItemCollection.Count == 0)
			{
				ULS.SendTraceTag(2487264u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "SPMicrofeedStore.CreateFoldersIfTheyDoNotExist : Public folder is missing so create it");
				SPListItem sPListItem = publishedList.AddItem();
				sPListItem.ID = 1;
				sPListItem["ContentTypeId"] = new SPContentTypeId("0x0120");
				sPListItem.FileSystemObjectType = SPFileSystemObjectType.Folder;
				sPListItem["Title"] = "FEB96200-6E92-41DB-856B-E8702BCDF33A";
				sPListItem.Update();
				ULS.SendTraceTag(2487265u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "SPMicrofeedStore.CreateFoldersIfTheyDoNotExist : Public folder was created");
			}
			SPListItemCollection sPListItemCollection2 = QueryForPrivateFolderItems(publishedList);
			if (sPListItemCollection2.Count == 0)
			{
				ULS.SendTraceTag(2487266u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "SPMicrofeedStore.CreateFoldersIfTheyDoNotExist : Private folder is missing so create it");
				SPListItem sPListItem2 = publishedList.AddItem();
				sPListItem2.ID = 2;
				sPListItem2["ContentTypeId"] = new SPContentTypeId("0x0120");
				sPListItem2.FileSystemObjectType = SPFileSystemObjectType.Folder;
				sPListItem2["Title"] = "AB922B82-8406-4E49-B17B-9057BDF09503";
				sPListItem2.Update();
				ULS.SendTraceTag(2487267u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "SPMicrofeedStore.CreateFoldersIfTheyDoNotExist : Private folder was created");
				UpdatePrivateFolderPermissions(webByStoreIdentifier, sPListItem2);
			}
		}
	}

	public static SPListItemCollection QueryForPrivateFolderItems(SPList microfeedList)
	{
		return QueryForItemsInFolder(microfeedList, "AB922B82-8406-4E49-B17B-9057BDF09503");
	}

	private static SPListItemCollection QueryForPublicFolderItems(SPList microfeedList)
	{
		return QueryForItemsInFolder(microfeedList, "FEB96200-6E92-41DB-856B-E8702BCDF33A");
	}

	private static SPListItemCollection QueryForItemsInFolder(SPList microfeedList, string folderTitle)
	{
		string query = string.Format(CultureInfo.InvariantCulture, "<Where><Eq><FieldRef Name=\"Title\"/><Value Type=\"Text\">{0}</Value></Eq></Where>", new object[1] { folderTitle });
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = query;
		return microfeedList.GetItems(sPQuery);
	}

	public static bool UpdatePrivateFolderPermissions(SPWeb web, SPListItem privateFolder)
	{
		ULS.SendTraceTag(2487296u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "SPMicrofeedStore.UpdatePrivateFolderPermissions : Updating private folder permissions");
		ULS.SendTraceTag(2487297u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "SPMicrofeedStore.UpdatePrivateFolderPermissions : Breaking Inheritance...");
		privateFolder.BreakRoleInheritance(copyRoleAssignments: false);
		ULS.SendTraceTag(2487300u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "SPMicrofeedStore.UpdatePrivateFolderPermissions : Removing any existing permissions on PrivateFolder");
		SPRoleAssignmentCollection roleAssignments = privateFolder.RoleAssignments;
		while (roleAssignments.Count > 0)
		{
			roleAssignments.Remove(0);
		}
		if (web.WebTemplateId == 21)
		{
			SPUser author = web.Author;
			ULS.SendTraceTag(2487298u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "SPMicrofeedStore.UpdatePrivateFolderPermissions : Set PrivateFolder Permissions for ListOwner [" + author.LoginName + "]");
			ULS.SendTraceTag(2487299u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "SPMicrofeedStore.UpdatePrivateFolderPermissions : ListOwner IsSiteAdmin = [" + author.IsSiteAdmin + "]");
			try
			{
				ULS.SendTraceTag(2487301u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "SPMicrofeedStore.UpdatePrivateFolderPermissions : Updating permissions for [" + author.LoginName + "]");
				SPRoleDefinition byType = web.RoleDefinitions.GetByType(SPRoleType.Contributor);
				SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(author.LoginName, string.Empty, string.Empty, string.Empty);
				sPRoleAssignment.RoleDefinitionBindings.Add(byType);
				privateFolder.RoleAssignments.Add(sPRoleAssignment);
				privateFolder.Update();
				ULS.SendTraceTag(2487302u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "SPMicrofeedStore.UpdatePrivateFolderPermissions : PrivateFolder Permissions successfully set");
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2487303u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedStore.UpdatePrivateFolderPermissions : Warning - Unable to Set PrivateFolder Permissions for User[" + author.LoginName + "]");
				ULS.SendTraceTag(2487304u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedStore.UpdatePrivateFolderPermissions : Warning - Failure Reason: [" + ex.ToString() + "]");
				return false;
			}
		}
		return true;
	}

	internal bool HandleDelete(Microsoft.Office.Server.Microfeed.SPMicrofeedData data)
	{
		using (new SPMonitoredScope("SPMicrofeedStore.HandleDelete:" + data.TargetIdentifier))
		{
			if (IsTargetLocal(data.StoreIdentifier))
			{
				SPListItem sPListItem = EnsureListItem(data, updateData: false, updateList: true, SPMicrofeedStoreOperationType.Delete);
				sPListItem.Delete();
				ULS.SendTraceTag(2159117u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.HandleDelete post successfully deleted");
				return true;
			}
			ULS.SendTraceTag(1902101u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.LocalUpdate : Non-Local targets may not be deleted via HandleDelete");
			throw new NotSupportedException();
		}
	}

	internal void AttachTo(Microsoft.Office.Server.Microfeed.SPMicrofeedData data, string name, byte[] bytes)
	{
		using (new SPMonitoredScope("SPMicrofeedStore.AttachTo(" + data.TargetIdentifier + ") : " + name))
		{
			SPListItem sPListItem = EnsureListItem(data, updateData: false, updateList: true, SPMicrofeedStoreOperationType.Update);
			sPListItem.Attachments.Add(name, bytes);
		}
	}

	[ClientCallableMethod]
	public void ExecutePendingOperations()
	{
		ULS.SendTraceTag(1902102u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.ExecutePendingOperations : Executing operations to {0} targets.", m_data.Count);
		if (!m_hasPendingOperations)
		{
			return;
		}
		if (m_executeAuxiliaryPostsAsynchronously)
		{
			ULS.SendTraceTag(1902103u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.ExecutePendingOperations : Executing asynchronously.");
			SPThreadPool.QueueUserWorkItemWithImpersonation(delegate
			{
				ExecutePendingOperationsInternal();
			}, null);
		}
		else
		{
			ULS.SendTraceTag(1902104u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.ExecutePendingOperations : Executing synchronously.");
			ExecutePendingOperationsInternal();
		}
	}

	private static Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext CreateAppContextFromNullSafeString(string url)
	{
		if (string.IsNullOrEmpty(url))
		{
			return new Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext(state: true);
		}
		return new Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext(new Uri(url));
	}

	private void ExecutePendingOperationsInternal(object __unused__ = null)
	{
		using (new SPMonitoredScope("SPMicrofeedStore.ExecutePendingOperationsInternal"))
		{
			ULS.SendTraceTag(1902105u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.ExecutePendingOperationsInternal : Processing queue.");
			foreach (KeyValuePair<string, IList<SPMicrofeedStoreOperation>> datum in m_data)
			{
				using Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext sPS2SAppExecutionContext = CreateAppContextFromNullSafeString(datum.Key);
				sPS2SAppExecutionContext.IsAppOnly = true;
				if (sPS2SAppExecutionContext.IsLocal)
				{
					ULS.SendTraceTag(1902106u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.ExecutePendingOperationsInternal : Executing locally for {0}", datum.Key);
					foreach (SPMicrofeedStoreOperation item in datum.Value)
					{
						ULS.SendTraceTag(1902147u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.ExecutePendingOperationsInternal : Processing {0}.", item.TargetIdentifier);
						Process(item);
					}
					continue;
				}
				ULS.SendTraceTag(1902148u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.ExecutePendingOperationsInternal : Executing remote batch for {0}", datum.Key);
				using (Microsoft.Office.Server.UserProfiles.SPS2SAppContext.Current.AllowRecursionScope())
				{
					MicrofeedStore microfeedStore = new MicrofeedStore(sPS2SAppExecutionContext.ClientContext);
					foreach (SPMicrofeedStoreOperation item2 in datum.Value)
					{
						ULS.SendTraceTag(1902149u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.ExecutePendingOperationsInternal : Processing {0}.", item2.TargetIdentifier);
						ClientProcess(microfeedStore, item2);
					}
					microfeedStore.ExecutePendingOperations();
					sPS2SAppExecutionContext.ClientContext.ExecuteQuery();
				}
			}
			m_hasPendingOperations = false;
			m_data.Clear();
		}
	}

	private static void ClientProcess(MicrofeedStore store, SPMicrofeedStoreOperation operation)
	{
		using (new SPMonitoredScope("SPMicrofeedStore.ClientProcess: Operation: " + operation.OperationType))
		{
			try
			{
				MicrofeedData microfeedData = ((operation.OperationType != SPMicrofeedStoreOperationType.Create) ? store.GetItem(operation.TargetIdentifier) : store.NewItem(operation.TargetIdentifier));
				Dictionary<string, object> dictionary = new Dictionary<string, object>();
				foreach (string item in operation.Data.PropsChanged)
				{
					dictionary[item] = operation.Data[item];
				}
				microfeedData.Data = dictionary;
				if (operation.UseSystemUpdate)
				{
					microfeedData.SystemUpdate();
				}
				else
				{
					microfeedData.Update();
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1902150u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedStore.ClientProcess Exception:[{0}]", ex.ToString());
			}
		}
	}

	private SPMicrofeedStatusCode Process(SPMicrofeedStoreOperation operation)
	{
		using (new SPMonitoredScope("SPMicrofeedStore.Process"))
		{
			try
			{
				LocalUpdate(operation.Data, operation.UseSystemUpdate, operation.OperationType);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1902151u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedStore.Process Exception:[{0}]", ex.ToString());
				return SPMicrofeedStatusCode.MicroBlogList_Error_Updating_Item;
			}
			return SPMicrofeedStatusCode.Success;
		}
	}

	private static SPList GetList(SPWeb web, string mfListUrl)
	{
		using (new SPMonitoredScope("SPMicrofeedStore.GetList: " + mfListUrl))
		{
			SPList list = web.GetList(mfListUrl);
			if (!list.RestrictUserUpdates)
			{
				ULS.SendTraceTag(2364436u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedStore.Query, invalid RestrictUserUpdates setting [{0}]", mfListUrl);
				throw new MicrofeedException(SPMicrofeedStatusCode.RestrictedListStorageCompromised);
			}
			return list;
		}
	}

	internal static string ContentTypeIDFromMicroBlogType(MicroBlogType itemType)
	{
		string text = null;
		if (itemType == (itemType & MicroBlogType.RefPosts))
		{
			return "0x01FDEEA0DA0A1DAF47EBBBB48143A3893553";
		}
		if (itemType == MicroBlogType.ReplyPost)
		{
			return "0x01FD59A0DF25F1E14AB882D2C87D4874CF84";
		}
		return "0x01FD4FB0210AB50249908EAA47E6BD3CFE8B";
	}

	internal SPListItem EnsureListItem(Microsoft.Office.Server.Microfeed.SPMicrofeedData data, bool updateData, bool updateList, SPMicrofeedStoreOperationType opType)
	{
		using (new SPMonitoredScope("SPMicrofeedStore.EnsureListItem:" + data.TargetIdentifier + " ; updateData: " + (updateData ? "yes" : "no")))
		{
			SPListItem sPListItem = data.ListItem;
			if (sPListItem == null)
			{
				bool flag = false;
				if (data.NewPost)
				{
					SPMFPDefinition microfeedPostDefinition = SPMFMgr.GetMicrofeedPostDefinition(data.DefinitionId);
					flag = microfeedPostDefinition.PersistToPrivateFolder;
					if (data.PromoteDefinitionToPrivateFolder)
					{
						ULS.SendTraceTag(2495439u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.EnsureListItem: Write to PrivateFolder because PromoteDefinitionToPrivateFolder is set.");
						flag = true;
					}
				}
				bool isWrite = !updateData || updateList;
				bool elevated = NeedsElevation(isWrite, flag);
				SPWeb webByStoreIdentifier = GetWebByStoreIdentifier(m_webCache, data.StoreIdentifier, elevated, validateFormDigest: false);
				string text = (data.StoreIdentifier.WebUri ?? new Uri(webByStoreIdentifier.Url)).ToString();
				if (!CanUserAccessStore(text, opType switch
				{
					SPMicrofeedStoreOperationType.Create => SPBasePermissions.AddListItems, 
					SPMicrofeedStoreOperationType.Delete => SPBasePermissions.DeleteListItems, 
					SPMicrofeedStoreOperationType.Read => SPBasePermissions.ViewListItems, 
					SPMicrofeedStoreOperationType.Update => SPBasePermissions.EditListItems, 
					_ => throw new MicrofeedException(SPMicrofeedStatusCode.InvalidRequest), 
				}))
				{
					throw new MicrofeedException(SPMicrofeedStatusCode.InsufficientPermissions);
				}
				using (new MBUtilities.SPSecCatchAccessDeniedException())
				{
					SPList publishedList = GetPublishedList(text, webByStoreIdentifier);
					if (publishedList != null)
					{
						if (publishedList.NoCrawl)
						{
							ULS.SendTraceTag(6354305u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedStore.EnsureListItem: No crawl setting is set on the Microfeed list for site {0}.  Posts may not show up in the following feed.", text.ToString());
						}
						if (data.NewPost)
						{
							string listUrl = UrlUtility.EnsureNoTrailingSlash(text) + "/Lists/PublishedFeed";
							string folderUrl = GetFolderUrl(listUrl, flag);
							sPListItem = publishedList.AddItem(folderUrl, SPFileSystemObjectType.File);
							sPListItem["ContentTypeId"] = ContentTypeIDFromMicroBlogType(data.ItemType);
						}
						else
						{
							sPListItem = MBUtilities.GetItemById(publishedList, data.StoreIdentifier.PostId);
							if (sPListItem == null)
							{
								SPWeb webByStoreIdentifier2 = GetWebByStoreIdentifier(m_webCache, data.StoreIdentifier, elevated: true, validateFormDigest: false);
								SPList publishedList2 = GetPublishedList(text, webByStoreIdentifier2);
								SPListItem itemById = MBUtilities.GetItemById(publishedList2, data.StoreIdentifier.PostId);
								if (itemById != null && !itemById.DoesUserHavePermissions(webByStoreIdentifier.CurrentUser, SPBasePermissions.ViewListItems))
								{
									throw new MicrofeedException(SPMicrofeedStatusCode.InsufficientPermissions);
								}
							}
						}
						if (sPListItem == null)
						{
							throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorPublishedFeedListItemNotFound);
						}
						if (sPListItem.ListItems != null)
						{
							sPListItem.ListItems.BeginLoadData();
						}
						data.ListItem = sPListItem;
						if (updateData)
						{
							data.UpdateFromListItem(sPListItem, Microsoft.Office.Server.Microfeed.MicrofeedConstants.FieldList_Default);
						}
					}
				}
			}
			return sPListItem;
		}
	}

	private static string GetFolderUrl(string listUrl, bool persistToPrivateFolder)
	{
		if (persistToPrivateFolder)
		{
			return listUrl + "/AB922B82-8406-4E49-B17B-9057BDF09503";
		}
		return listUrl + "/FEB96200-6E92-41DB-856B-E8702BCDF33A";
	}

	private static void OnAfterUpdate(SPListItem item, Microsoft.Office.Server.Microfeed.SPMicrofeedData data)
	{
		data.DefinitionId = (int)item["DefinitionId"];
		if (!data.NewPost)
		{
			return;
		}
		data.RefreshTargetIdentifier(item);
		data.NewPost = false;
		ULS.SendTraceTag(1902152u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.OnAfterUpdate : New item identifier {0}", data.TargetIdentifier);
		if (data.ItemType == MicroBlogType.RefMention)
		{
			using (new SPServiceContextScope(data.StoreIdentifier.ServiceContext))
			{
				IncrementUnreadAtMentionCountForAccountName(data.Owner);
			}
		}
	}

	[ClientCallable]
	internal void IncrementUnreadAtMentionCount(string accountName)
	{
		IncrementUnreadAtMentionCountForAccountName(accountName);
	}

	internal static void IncrementUnreadAtMentionCountForAccountName(string accountName)
	{
		UserProfile userProfile = MBUtilities.GetUserProfile(accountName, SPServiceContext.Current);
		IncrementUnreadAtMentionCount(userProfile);
	}

	internal static void IncrementUnreadAtMentionCount(UserProfile profile, SPWeb web = null)
	{
		if (profile == null)
		{
			throw new ArgumentNullException("profile");
		}
		if (!profile.PersonalSiteCapabilities.HasFlag(PersonalSiteCapabilities.Social))
		{
			return;
		}
		using Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext sPS2SAppExecutionContext = new Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext(profile, web, appOnly: true);
		if (sPS2SAppExecutionContext.IsLocal)
		{
			MicroBlogEntity mbpEntity = new MicroBlogEntity(profile);
			Microsoft.Office.Server.Microfeed.MicrofeedProfile microfeedProfile = new Microsoft.Office.Server.Microfeed.MicrofeedProfile(mbpEntity);
			microfeedProfile.IncrementUnreadMentionsCount();
		}
		else
		{
			sPS2SAppExecutionContext.GetApplication<SPMicrofeedStoreProxy>().IncrementUnreadAtMentionCount(profile.AccountName);
		}
	}

	[ClientCallable]
	internal void SetPostLikeStatus(string accountName, string postId, bool like)
	{
		UserProfile userProfile = MBUtilities.GetUserProfile(accountName, SPServiceContext.Current);
		SetPostLikeStatus(userProfile, postId, like);
	}

	internal static void SetPostLikeStatus(UserProfile profile, string postId, bool like, SPWeb web = null)
	{
		if (profile == null)
		{
			throw new ArgumentNullException("profile");
		}
		if (!profile.PersonalSiteCapabilities.HasFlag(PersonalSiteCapabilities.Social))
		{
			return;
		}
		using Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext sPS2SAppExecutionContext = new Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext(profile, web, appOnly: true);
		if (sPS2SAppExecutionContext.IsLocal)
		{
			SPMicrofeedManager sPMicrofeedManager = new SPMicrofeedManager(profile);
			sPMicrofeedManager.CurrentUser.SetAsSelfForPrivateProfileOperation = true;
			Microsoft.Office.Server.Microfeed.MicrofeedProfile microfeedProfile = new Microsoft.Office.Server.Microfeed.MicrofeedProfile(sPMicrofeedManager.CurrentUser);
			microfeedProfile.SetLikedPost(postId, like ? Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.Like : Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.UnLike);
		}
		else
		{
			sPS2SAppExecutionContext.GetApplication<SPMicrofeedStoreProxy>().SetPostLikeStatus(profile.AccountName, postId, like);
		}
	}

	[ClientCallable]
	internal string GetSocialProperties(string accountName)
	{
		UserProfile userProfile = MBUtilities.GetUserProfile(accountName, SPServiceContext.Current);
		return GetSocialProperties(userProfile);
	}

	internal static string GetSocialProperties(UserProfile profile, SPWeb web = null)
	{
		if (profile == null)
		{
			throw new ArgumentNullException("profile");
		}
		if (profile.PersonalSiteCapabilities.HasFlag(PersonalSiteCapabilities.Social))
		{
			using (Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext sPS2SAppExecutionContext = new Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext(profile, web, appOnly: true))
			{
				if (sPS2SAppExecutionContext.IsLocal)
				{
					using (Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = new Microsoft.Office.Server.UserProfiles.SPSocialDataStore(sPS2SAppExecutionContext.Web, MBUtilities.UriToString(sPS2SAppExecutionContext.Url)))
					{
						Microsoft.Office.Server.UserProfiles.MicroBlogInfo microblogInfo = sPSocialDataStore.GetMicroblogInfo();
						return microblogInfo.SocialProperties;
					}
				}
				return sPS2SAppExecutionContext.GetApplication<SPMicrofeedStoreProxy>().GetSocialProperties(profile.AccountName);
			}
		}
		return string.Empty;
	}

	public void Dispose()
	{
		ExecutePendingOperations();
		m_webCache.Dispose();
	}
}
