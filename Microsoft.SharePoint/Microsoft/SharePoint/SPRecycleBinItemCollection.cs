using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPRecycleBinItem" /> objects.</summary>
[ClientCallableType(Name = "RecycleBinItemCollection", ServerTypeId = "{9bfb60cf-1aca-484c-a845-5f2d4ef20865}", CollectionIndexerMethodClientName = "GetById", CollectionChildItemType = typeof(SPRecycleBinItem), SampleUrl = "{apiroot}/web/RecycleBin")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPRecycleBinItemCollection : SPBaseCollection
{
	private readonly SPWeb m_web;

	private readonly SPSite m_site;

	internal object[,] m_properties;

	private bool m_bContentInited;

	private int m_numberOfItems;

	private readonly SPRecycleBinType m_binType;

	private bool m_fromUI;

	private SPRecycleBinItemCollectionPosition m_itemCollectionPosition;

	internal Dictionary<Guid, SPWeb> m_dictWebs = new Dictionary<Guid, SPWeb>();

	private Guid m_LastProcessedId;

	/// <summary>Gets the parent Web site of the end-user Recycle Bin.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the parent Web site.</returns>
	public SPWeb Web => m_web;

	/// <summary>Gets the parent site collection of the site-collection Recycle Bin.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the parent site collection.</returns>
	public SPSite Site
	{
		get
		{
			if (m_site != null)
			{
				return m_site;
			}
			return m_web.Site;
		}
	}

	private SPWebApplication WebApplication
	{
		get
		{
			if (Site != null)
			{
				return Site.WebApplication;
			}
			return Web.Site.WebApplication;
		}
	}

	/// <summary>Gets the type of Recycle Bin.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRecycleBinType" /> value that indicates the type of Recycle Bin.</returns>
	public SPRecycleBinType BinType => m_binType;

	/// <summary>Gets the number of Recycle Bin items in the collection.</summary>
	/// <returns>A 32-bit integer that indicates the number of Recycle Bin items.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			EnsureContent();
			return m_numberOfItems;
		}
	}

	/// <summary>Gets an object that is used to obtain the next set of rows in a paged view of the Recycle Bin.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRecycleBinItemCollectionPosition" /> object.</returns>
	public SPRecycleBinItemCollectionPosition ItemCollectionPosition => m_itemCollectionPosition;

	internal override bool IsDirty => !m_bContentInited;

	/// <summary>Gets the Recycle Bin item at the specified index in the collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRecycleBinItem" /> object that represents the Recycle Bin item.</returns>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public SPRecycleBinItem this[int index]
	{
		get
		{
			if (index < 0 || index >= Count)
			{
				throw new ArgumentOutOfRangeException("index");
			}
			return new SPRecycleBinItem(this, index);
		}
	}

	/// <summary>Used in bulk processing functions for deleting, restoring, or moving recycle bin items to get the GUID of the last recycle bin item that has been processed.</summary>
	/// <returns>A System.Guid that identifies the last recycle bin item that has been processed.</returns>
	public Guid LastProcessedId => m_LastProcessedId;

	internal SPRecycleBinItemCollection(SPWeb web)
	{
		m_web = web;
		m_binType = SPRecycleBinType.RecycleBin;
	}

	internal SPRecycleBinItemCollection(SPSite site, SPRecycleBinType binType)
	{
		m_site = site;
		m_binType = binType;
	}

	internal SPRecycleBinItemCollection(SPWeb web, object[,] properties, int itemCount, SPRecycleBinItemCollectionPosition itemCollectionPosition)
	{
		m_web = web;
		m_binType = SPRecycleBinType.RecycleBin;
		m_properties = properties;
		m_numberOfItems = itemCount;
		m_fromUI = true;
		m_bContentInited = true;
		m_itemCollectionPosition = itemCollectionPosition;
	}

	internal SPRecycleBinItemCollection(SPSite site, object[,] properties, int itemCount, SPRecycleBinItemCollectionPosition itemCollectionPosition)
	{
		m_site = site;
		m_binType = SPRecycleBinType.SiteRecycleBin;
		m_properties = properties;
		m_numberOfItems = itemCount;
		m_fromUI = true;
		m_bContentInited = true;
		m_itemCollectionPosition = itemCollectionPosition;
	}

	internal void EnsureContent()
	{
		if (!m_bContentInited)
		{
			object pvarItems = null;
			uint pdwNumberOfItems = 0u;
			if (BinType == SPRecycleBinType.SiteRecycleBin)
			{
				m_site.Request.GetAdminRecycleBinItems(m_site.Url, out pvarItems, out pdwNumberOfItems);
			}
			else
			{
				m_web.Request.GetRecycleBinItems(m_web.Url, out pvarItems, out pdwNumberOfItems);
			}
			m_properties = (object[,])pvarItems;
			m_numberOfItems = (int)pdwNumberOfItems;
			m_bContentInited = true;
		}
	}

	internal void SetAsDirty()
	{
		if (!m_fromUI)
		{
			m_bContentInited = false;
		}
	}

	internal override void Undirty()
	{
		EnsureContent();
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	private int FindRowIndex(Guid id)
	{
		for (int i = 0; i < Count; i++)
		{
			if (id == new Guid((byte[])m_properties[11, i]))
			{
				return i;
			}
		}
		return -1;
	}

	/// <summary>Returns the Recycle Bin item with the specified ID from the collection.</summary>
	/// <param name="id">A System.Guid object that specifies the item to return.</param>
	[ClientCallableMethod(Name = "GetById", CacheReturnValue = true, OperationType = OperationType.Read)]
	public SPRecycleBinItem GetItemById(Guid id)
	{
		int num = FindRowIndex(id);
		if (num >= 0)
		{
			return new SPRecycleBinItem(this, num);
		}
		throw new ArgumentException();
	}

	private Guid[] GetSortedIds(out SPRecycleBinItemType[] itemTypes)
	{
		Guid[] array = new Guid[Count];
		itemTypes = new SPRecycleBinItemType[Count];
		SPRecycleBinItem[] array2 = new SPRecycleBinItem[Count];
		for (int i = 0; i < Count; i++)
		{
			ref Guid reference = ref array[i];
			reference = new Guid((byte[])m_properties[11, i]);
			array2[i] = this[i];
		}
		Array.Sort(array2, array, null);
		for (int j = 0; j < array2.Length; j++)
		{
			itemTypes[j] = array2[j].ItemType;
		}
		return array;
	}

	private Guid[] GetSortedIds(Guid[] ids, out SPRecycleBinItemType[] itemTypes)
	{
		itemTypes = new SPRecycleBinItemType[ids.Length];
		if (ids.Length < 1)
		{
			return ids;
		}
		if (ids.Length == 1)
		{
			SPRecycleBinItem itemById = GetItemById(ids[0]);
			if (itemById != null)
			{
				itemTypes[0] = itemById.ItemType;
			}
			return ids;
		}
		SPRecycleBinItem[] array = new SPRecycleBinItem[ids.Length];
		for (int i = 0; i < ids.Length; i++)
		{
			int num = FindRowIndex(ids[i]);
			if (num == -1)
			{
				throw new ArgumentException("ids");
			}
			array[i] = this[num];
		}
		Array.Sort(array, ids, null);
		for (int j = 0; j < array.Length; j++)
		{
			itemTypes[j] = array[j].ItemType;
		}
		return ids;
	}

	private Guid[] GetSortedFirstStageIds()
	{
		ArrayList arrayList = new ArrayList();
		for (int i = 0; i < Count; i++)
		{
			if (this[i].ItemState == SPRecycleBinItemState.FirstStageRecycleBin)
			{
				arrayList.Add(this[i]);
			}
		}
		arrayList.Sort();
		Guid[] array = new Guid[arrayList.Count];
		for (int j = 0; j < arrayList.Count; j++)
		{
			ref Guid reference = ref array[j];
			reference = ((SPRecycleBinItem)arrayList[j]).ID;
		}
		return array;
	}

	private Guid[] GetSortedSecondStageIds()
	{
		ArrayList arrayList = new ArrayList();
		for (int i = 0; i < Count; i++)
		{
			if (this[i].ItemState == SPRecycleBinItemState.SecondStageRecycleBin)
			{
				arrayList.Add(this[i]);
			}
		}
		arrayList.Sort();
		Guid[] array = new Guid[arrayList.Count];
		for (int j = 0; j < arrayList.Count; j++)
		{
			ref Guid reference = ref array[j];
			reference = ((SPRecycleBinItem)arrayList[j]).ID;
		}
		return array;
	}

	/// <summary>Moves the item from the end-user Recycle Bin to the second stage of the site-collection Recycle Bin based on the specified IDs.</summary>
	/// <param name="ids">A System.Guid array that specifies the Recycle Bin items to move to the second-stage Recycle Bin.</param>
	public void MoveToSecondStage(Guid[] ids)
	{
		MoveToSecondStage(ids, deleteIfTooBig: false);
	}

	/// <summary>Moves the item from the end-user Recycle Bin to the second stage of the site-collection Recycle Bin based on the specified IDs, and on a Boolean value that specifies whether to delete an item if it is too large for the second stage.</summary>
	/// <param name="ids">A System.Guid array that specifies the Recycle Bin items to move to the second-stage Recycle Bin.</param>
	/// <param name="deleteIfTooBig">true to delete an item permanently if the item is too big for the second-stage Recycle Bin; otherwise, false.</param>
	public void MoveToSecondStage(Guid[] ids, bool deleteIfTooBig)
	{
		if (BinType != SPRecycleBinType.RecycleBin && BinType != SPRecycleBinType.SiteRecycleBin)
		{
			throw new InvalidOperationException();
		}
		if (WebApplication.SecondStageRecycleBinQuota == 0)
		{
			throw new InvalidOperationException();
		}
		if (ids != null && ids.Length != 0)
		{
			for (int i = 0; i < ids.Length; i++)
			{
				m_LastProcessedId = ids[i];
				SPRecycleBinUtility.MoveToSecondStage(Site, Web, ids[i]);
			}
			SetAsDirty();
		}
	}

	/// <summary>Moves all items from the end-user Recycle Bin to the second stage of the site-collection Recycle Bin.</summary>
	public void MoveAllToSecondStage()
	{
		if (WebApplication.SecondStageRecycleBinQuota == 0)
		{
			throw new InvalidOperationException();
		}
		Guid[] sortedFirstStageIds = GetSortedFirstStageIds();
		if (sortedFirstStageIds.Length > 0)
		{
			for (int i = 0; i < sortedFirstStageIds.Length; i++)
			{
				m_LastProcessedId = sortedFirstStageIds[i];
				SPRecycleBinUtility.MoveToSecondStage(Site, Web, sortedFirstStageIds[i]);
			}
			SetAsDirty();
		}
	}

	/// <summary>Deletes the specified item from the Recycle Bin permanently.</summary>
	/// <param name="ids">A System.Guid object that specifies the item to delete.</param>
	public void Delete(Guid[] ids)
	{
		if (ids == null || ids.Length == 0)
		{
			return;
		}
		if (Site.ContentDatabase.SupportsRecycleBin3Functions && !m_bContentInited)
		{
			SPRecycleBinItemCollection recycleBinItemsByIds = SPRecycleBinUtility.GetRecycleBinItemsByIds(Site, Web, ids);
			if (!recycleBinItemsByIds.m_bContentInited)
			{
				throw new InvalidOperationException("pre-emptive exit of recursive loop");
			}
			recycleBinItemsByIds.Delete(ids);
		}
		else
		{
			if (ids.Length > 1)
			{
				ids = GetSortedIds(ids, out var _);
				Array.Reverse(ids);
			}
			DeleteCore(ids, ignoreNotFound: false);
		}
	}

	private void DeleteCore(Guid[] ids, bool ignoreNotFound)
	{
		if (ids != null && ids.Length != 0)
		{
			foreach (Guid id in ids)
			{
				DeleteApp(id);
			}
			SPRecycleBinUtility.Delete(Site, Web, ids, ignoreNotFound, out var returnValue, out m_LastProcessedId);
			SetAsDirty();
			if ((-2147024896 | returnValue) == -2147024860)
			{
				throw new SPQueryThrottledException();
			}
			if (returnValue != 0)
			{
				throw new ArgumentOutOfRangeException("ids");
			}
		}
	}

	internal void RestoreApp(Guid id)
	{
		SPRecycleBinItem itemById = GetItemById(id);
		if (itemById != null && itemById.ItemType == SPRecycleBinItemType.App)
		{
			itemById.Restore();
		}
	}

	internal void DeleteApp(Guid id)
	{
		SPRecycleBinItem itemById = GetItemById(id);
		if (itemById != null && itemById.ItemType == SPRecycleBinItemType.App)
		{
			itemById.DeleteApp();
		}
	}

	/// <summary>Restores the specified Recycle Bin items to their original locations.</summary>
	/// <param name="ids">A System.Guid array that specifies the Recycle Bin items to restore.</param>
	public void Restore(Guid[] ids)
	{
		Restore(ids, bIgnoreExistingItems: false, bRenameExistingItems: false);
	}

	internal void Restore(Guid[] ids, bool bIgnoreExistingItems, bool bRenameExistingItems)
	{
		if (ids == null || ids.Length == 0)
		{
			return;
		}
		if (Site.ContentDatabase.SupportsRecycleBin3Functions && !m_bContentInited)
		{
			SPRecycleBinItemCollection recycleBinItemsByIds = SPRecycleBinUtility.GetRecycleBinItemsByIds(Site, Web, ids);
			if (!recycleBinItemsByIds.m_bContentInited)
			{
				throw new InvalidOperationException("pre-emptive exit of recursive loop");
			}
			recycleBinItemsByIds.Restore(ids, bIgnoreExistingItems, bRenameExistingItems);
		}
		else
		{
			ids = GetSortedIds(ids, out var itemTypes);
			RestoreCore(ids, itemTypes, bIgnoreExistingItems, bRenameExistingItems);
		}
	}

	private void RestoreCore(Guid[] ids, SPRecycleBinItemType[] types, bool bIgnoreExistingItems, bool bRenameExistingItems)
	{
		if (ids == null || ids.Length == 0)
		{
			return;
		}
		SP2DSafeArrayWriter sP2DSafeArrayWriter = new SP2DSafeArrayWriter();
		bool flag = false;
		try
		{
			if (ids.Length > 1)
			{
				if (BinType == SPRecycleBinType.SiteRecycleBin)
				{
					for (int i = 0; i < ids.Length; i++)
					{
						SQM.DpIncrementOne(SQMDP.DATAID_RECYCLERESTORES);
						m_LastProcessedId = ids[i];
						int num = 1;
						for (int j = 0; j < num; j++)
						{
							try
							{
								if (types[i] == SPRecycleBinItemType.App)
								{
									RestoreApp(ids[i]);
									continue;
								}
								if (types[i] == SPRecycleBinItemType.Web)
								{
									flag = true;
								}
								Site.Request.RestoreAdminRecycleBinItem(Site.Url, ids[i], sP2DSafeArrayWriter);
							}
							catch (SPException ex)
							{
								if (ex.ErrorCode != -2147024816)
								{
									throw;
								}
								if (bRenameExistingItems && j == 0)
								{
									if (FRenameExistingItem(m_LastProcessedId))
									{
										num = 2;
									}
									else if (!bIgnoreExistingItems)
									{
										throw;
									}
								}
								else if (!bIgnoreExistingItems)
								{
									throw;
								}
							}
						}
					}
				}
				else
				{
					for (int k = 0; k < ids.Length; k++)
					{
						SQM.DpIncrementOne(SQMDP.DATAID_RECYCLERESTORES);
						m_LastProcessedId = ids[k];
						int num2 = 1;
						for (int l = 0; l < num2; l++)
						{
							try
							{
								if (types[k] == SPRecycleBinItemType.App)
								{
									RestoreApp(ids[k]);
									continue;
								}
								if (types[k] == SPRecycleBinItemType.Web)
								{
									flag = true;
								}
								Web.Request.RestoreRecycleBinItem(Web.Url, ids[k], sP2DSafeArrayWriter);
							}
							catch (SPException ex2)
							{
								if (ex2.ErrorCode != -2147024816)
								{
									throw;
								}
								if (bRenameExistingItems && l == 0)
								{
									if (FRenameExistingItem(m_LastProcessedId))
									{
										num2 = 2;
									}
									else if (!bIgnoreExistingItems)
									{
										throw;
									}
								}
								else if (!bIgnoreExistingItems)
								{
									throw;
								}
							}
						}
					}
				}
			}
			else if (ids.Length == 1)
			{
				SQM.DpIncrementOne(SQMDP.DATAID_RECYCLERESTORES);
				m_LastProcessedId = ids[0];
				if (types[0] == SPRecycleBinItemType.Web)
				{
					flag = true;
				}
				int num3 = 1;
				for (int m = 0; m < num3; m++)
				{
					try
					{
						if (types[0] == SPRecycleBinItemType.App)
						{
							RestoreApp(m_LastProcessedId);
						}
						else if (BinType == SPRecycleBinType.SiteRecycleBin)
						{
							Site.Request.RestoreAdminRecycleBinItem(Site.Url, m_LastProcessedId, sP2DSafeArrayWriter);
						}
						else
						{
							Web.Request.RestoreRecycleBinItem(Web.Url, m_LastProcessedId, sP2DSafeArrayWriter);
						}
					}
					catch (SPException ex3)
					{
						if (ex3.ErrorCode != -2147024816)
						{
							throw;
						}
						if (bRenameExistingItems && m == 0)
						{
							if (FRenameExistingItem(m_LastProcessedId))
							{
								num3 = 2;
							}
							else if (!bIgnoreExistingItems)
							{
								throw;
							}
						}
						else if (!bIgnoreExistingItems)
						{
							throw;
						}
					}
				}
			}
			if (flag)
			{
				ULS.SendTraceTag(1975833u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Items restored. Checking if parent site collection {0} needs upgrade", Site.Url);
				if (Site.NeedsUpgradeByType(versionUpgrade: false, recursive: true))
				{
					ULS.SendTraceTag(1975834u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Site collection {0} needs upgrade. Running B2B upgrade on it.", Site.Url);
					Site.RunUpgradeSiteSession(versionUpgrade: false, queueOnly: false, sendEmail: false);
				}
			}
		}
		catch (SPQueryThrottledException)
		{
			throw;
		}
		catch (SPException ex5)
		{
			if (ids.Length == 1 && ex5.ErrorCode == -2147023728)
			{
				SQM.DpIncrementOne(SQMDP.DATAID_RECYCLERESTOREOTHERCONFLICTS);
				throw new ArgumentOutOfRangeException("ids");
			}
			SPRecycleBinRestoreErrorData errorData = SPRecycleBinRestoreErrorData.GetErrorData(ex5, GetItemById(m_LastProcessedId), sP2DSafeArrayWriter);
			SPRecycleBinUtility.ThrowAppropriateRestoreException(errorData);
			throw;
		}
		SetAsDirty();
	}

	private bool FRenameExistingItem(Guid id)
	{
		if (!Site.ContentDatabase.SupportsPrefixSuffixForUniqueFileName)
		{
			return false;
		}
		int num = FindRowIndex(id);
		if (num >= 0)
		{
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				try
				{
					SPRecycleBinItem sPRecycleBinItem = new SPRecycleBinItem(this, num);
					if (sPRecycleBinItem.ItemType == SPRecycleBinItemType.File)
					{
						string strUrl = SPUtility.StoreUrlComponentsToServerUrl(sPRecycleBinItem.DirName, sPRecycleBinItem.LeafName);
						SPFile file = sPRecycleBinItem.Web.GetFile(strUrl);
						if (file.Exists)
						{
							ULS.SendTraceTag(7354273u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Attempting file rename to allow restore from the recycle bin. File {0} in Site {1}", file.UniqueId.ToString("B"), Site.ID.ToString("B"));
							string uniqueFilename = file.ParentFolder.GetUniqueFilename(sPRecycleBinItem.LeafName, "(", ")");
							string newUrl = SPUtility.StoreUrlComponentsToServerUrl(sPRecycleBinItem.DirName, uniqueFilename);
							file.MoveTo(newUrl);
							return true;
						}
					}
					else if (sPRecycleBinItem.ItemType == SPRecycleBinItemType.Folder)
					{
						string strUrl2 = SPUtility.StoreUrlComponentsToServerUrl(sPRecycleBinItem.DirName, sPRecycleBinItem.LeafName);
						SPFolder folder = sPRecycleBinItem.Web.GetFolder(strUrl2);
						if (folder.Exists)
						{
							ULS.SendTraceTag(7354274u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Attempting folder rename to allow restore from the recycle bin. Folder {0} in Site {1}", folder.UniqueId.ToString("B"), Site.ID.ToString("B"));
							string uniqueFilename2 = folder.ParentFolder.GetUniqueFilename(sPRecycleBinItem.LeafName, "(", ")");
							string strNewUrl = SPUtility.StoreUrlComponentsToServerUrl(sPRecycleBinItem.DirName, uniqueFilename2);
							folder.MoveTo(strNewUrl);
							return true;
						}
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(7354275u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Exception thrown attempting to rename the file or folder for recycle bin item {0} in Site {1}. Details: {2}", id.ToString("B"), Site.ID.ToString("B"), ex.Message);
				}
			}
		}
		return false;
	}

	/// <summary>Deletes permanently all items from the Recycle Bin.</summary>
	[ClientCallableMethod(ClientMethodEndCodeSnippet = "EmptyCollectionData();")]
	public void DeleteAll()
	{
		SPRecycleBinItemType[] itemTypes;
		Guid[] sortedIds = GetSortedIds(out itemTypes);
		Array.Reverse(sortedIds);
		DeleteCore(sortedIds, ignoreNotFound: true);
	}

	/// <summary>Restores all the Recycle Bin items to their original locations.</summary>
	[ClientCallableExceptionConstraint(FixedId = "ex2", ErrorCode = -2147024713, Condition = "Another list with the same name already exists in the original location.", ErrorType = typeof(SPException))]
	[ClientCallableExceptionConstraint(FixedId = "ex3", ErrorCode = -2130575168, Condition = "Recycle Bin item contains duplicate field values for a field where Field.EnforceUniqueValues is TRUE.", ErrorType = typeof(SPException))]
	[ClientCallableExceptionConstraint(FixedId = "ex4", ErrorCode = -2147024816, Condition = "Another file or folder with the same name already exists in the original location.", ErrorType = typeof(SPException))]
	[ClientCallableMethod(ClientMethodEndCodeSnippet = "EmptyCollectionData();")]
	public void RestoreAll()
	{
		RestoreAll(ignoreExistingItems: false);
	}

	public void RestoreAll(bool ignoreExistingItems)
	{
		SPRecycleBinItemType[] itemTypes;
		Guid[] sortedIds = GetSortedIds(out itemTypes);
		RestoreCore(sortedIds, itemTypes, ignoreExistingItems, bRenameExistingItems: false);
	}

	internal void DeleteAllSecondStageItems()
	{
		if (BinType != SPRecycleBinType.SiteRecycleBin)
		{
			throw new InvalidOperationException();
		}
		Guid[] sortedSecondStageIds = GetSortedSecondStageIds();
		Array.Reverse(sortedSecondStageIds);
		DeleteCore(sortedSecondStageIds, ignoreNotFound: true);
	}
}
