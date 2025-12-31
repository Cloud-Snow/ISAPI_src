using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities.Security;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Meetings;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Utilities;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class SPFolderHierarchy : IEnumerable<SPListItem>, IEnumerable<SPFolder>, IEnumerable
{
	private SPFolderHierarchy m_hierarchyParent;

	private SPList m_list;

	private bool m_fIncludeDocsets;

	private bool m_fMeetingWorkspace;

	private string m_strViewFields;

	private bool m_fViewFieldsOnly;

	private string m_strFolderUrl;

	private string m_strFolderWebRelativeUrl;

	private bool m_recursive;

	private SPFolderHierarchy m_hierarchyRoot;

	private SortedList<string, SPListItem> m_folders;

	private int m_folderStartIndex;

	private int m_folderEndIndex;

	private SPQueryThrottledException m_throttledEx;

	private SPFolderCollection m_foldersThrottledFallback;

	private static readonly string QueryForFolders = "<Where><Eq><FieldRef Name='FSObjType'/><Value Type='Integer'>" + 1.ToString(CultureInfo.InvariantCulture) + "</Value></Eq></Where>" + ContentIterator.ItemEnumerationOrderByID;

	public SPList List => m_list;

	public string FolderUrl => m_strFolderUrl;

	internal string FolderWebRelativeUrl => m_strFolderWebRelativeUrl;

	internal bool Recursive => m_recursive;

	public bool IncludeDocsets => m_fIncludeDocsets;

	public SPFolderHierarchy ParentHierarchy => m_hierarchyParent;

	public SPFolderHierarchy RootHierarchy => m_hierarchyRoot;

	public int Count
	{
		get
		{
			ThrowIfRecursiveThrottledMode();
			checked
			{
				if (Recursive || ThrottledMode)
				{
					return EndIndex - StartIndex;
				}
				int num = 0;
				foreach (SPListItem item in (IEnumerable<SPListItem>)this)
				{
					_ = item;
					num++;
				}
				return num;
			}
		}
	}

	public SPListItem this[string strFolderUrl]
	{
		get
		{
			if (!TryGetFolderItem(strFolderUrl, out var folderItem))
			{
				throw new DirectoryNotFoundException(strFolderUrl);
			}
			return folderItem;
		}
	}

	internal SPListItem this[int iFolder]
	{
		get
		{
			ThrowIfRecursiveThrottledMode();
			if (ThrottledMode)
			{
				return ThrottledFolders[iFolder].Item;
			}
			return Folders[Folders.Keys[iFolder]];
		}
	}

	private SortedList<string, SPListItem> Folders
	{
		get
		{
			ThrowIfThrottledMode();
			return m_folders;
		}
	}

	internal SPFolderCollection ThrottledFolders
	{
		get
		{
			ThrowIfRecursiveThrottledMode();
			if (!ThrottledMode)
			{
				throw new InvalidOperationException();
			}
			return m_foldersThrottledFallback;
		}
	}

	internal int StartIndex
	{
		get
		{
			ThrowIfRecursiveThrottledMode();
			return m_folderStartIndex;
		}
	}

	internal int EndIndex
	{
		get
		{
			ThrowIfRecursiveThrottledMode();
			return m_folderEndIndex;
		}
	}

	public bool ThrottledMode
	{
		get
		{
			EnsureFolderHierarchy();
			return m_throttledEx != null;
		}
	}

	public SPFolderHierarchy(SPList list)
		: this(list, fIncludeDocsets: false)
	{
	}

	public SPFolderHierarchy(SPList list, bool fIncludeDocsets)
		: this(list, fIncludeDocsets, ContentIterator.FolderCoreViewFields, fViewFieldsOnly: true)
	{
	}

	public SPFolderHierarchy(SPList list, string strViewFields, bool fViewFieldsOnly)
		: this(list, fIncludeDocsets: false, strViewFields, fViewFieldsOnly)
	{
	}

	public SPFolderHierarchy(SPList list, bool fIncludeDocsets, string strViewFields, bool fViewFieldsOnly)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		m_list = list;
		m_fIncludeDocsets = fIncludeDocsets;
		m_fMeetingWorkspace = SPMeeting.IsMeetingWorkspaceWeb(list.ParentWeb);
		m_strViewFields = strViewFields;
		m_fViewFieldsOnly = fViewFieldsOnly;
		m_strFolderUrl = List.RootFolder.ServerRelativeUrl;
		m_strFolderWebRelativeUrl = List.RootFolder.Url;
		m_recursive = true;
		m_hierarchyRoot = this;
	}

	private SPFolderHierarchy(SPFolderHierarchy hierarchyParent, string strFolderUrl, bool recursive)
	{
		if (hierarchyParent == null)
		{
			throw new ArgumentNullException("hierarchyParent");
		}
		m_hierarchyParent = hierarchyParent;
		m_list = ParentHierarchy.List;
		m_strFolderUrl = strFolderUrl;
		m_recursive = recursive;
		m_hierarchyRoot = ParentHierarchy.RootHierarchy;
	}

	internal void ThrowIfThrottledMode()
	{
		if (ThrottledMode)
		{
			ThrowThrottledException(FolderUrl, m_throttledEx);
		}
	}

	internal void ThrowIfRecursiveThrottledMode()
	{
		if (ThrottledMode && Recursive)
		{
			ThrowThrottledException(FolderUrl, m_throttledEx);
		}
	}

	internal static void ThrowThrottledException(string folderUrl, Exception exInner)
	{
		ULS.SendTraceTag(1651863858u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Monitorable, "Throttling exception enumerating folders for {0}", folderUrl);
		throw new SPQueryThrottledException(StringResourceManager.GetString("Exception_FoldersQueryThrottledException"), exInner);
	}

	public SPFolderHierarchy GetSubFolders(string strFolderUrl)
	{
		return GetSubFolders(strFolderUrl, recursive: false);
	}

	public SPFolderHierarchy GetSubFolders(string strFolderUrl, bool recursive)
	{
		return new SPFolderHierarchy(this, strFolderUrl, recursive);
	}

	public bool TryGetFolderItem(string strFolderUrl, out SPListItem folderItem)
	{
		folderItem = null;
		if (ThrottledMode)
		{
			if (TryGetFolder(strFolderUrl, out var folder))
			{
				folderItem = folder.Item;
			}
		}
		else if (!Folders.TryGetValue(strFolderUrl + "/", out folderItem))
		{
			folderItem = null;
		}
		return folderItem != null;
	}

	public bool TryGetFolder(string strFolderUrl, out SPFolder folder)
	{
		SPListItem folderItem;
		if (ThrottledMode)
		{
			if (Recursive)
			{
				TryGetFolderByUrl(List.ParentWeb, strFolderUrl, out folder);
			}
			else
			{
				try
				{
					folder = ThrottledFolders[strFolderUrl];
				}
				catch
				{
					folder = null;
				}
			}
		}
		else if (TryGetFolderItem(strFolderUrl, out folderItem))
		{
			folder = folderItem.Folder;
		}
		else if (RootHierarchy.FolderUrl.Equals(strFolderUrl, StringComparison.OrdinalIgnoreCase))
		{
			folder = RootHierarchy.List.RootFolder;
		}
		else
		{
			folder = null;
		}
		return folder != null;
	}

	public static bool TryGetFolderByUrl(SPWeb web, string folderUrl, out SPFolder folder)
	{
		return TryGetFolderByUrl(web, folderUrl, fCheckIfExists: false, out folder);
	}

	public static bool TryGetFolderByUrl(SPWeb web, string folderUrl, bool fCheckIfExists, out SPFolder folder)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		try
		{
			folder = web.GetFolder(folderUrl);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(963933050u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "TryGetFolderByUrl: Exception get folder from url {0} {1}", folderUrl, ex.Message);
			folder = null;
		}
		if (fCheckIfExists && folder != null && !folder.Exists)
		{
			folder = null;
		}
		return folder != null;
	}

	public static SPFolder GetSiteCollectionResourceFolder(SPSite site, string strFolderName, bool fEnsure)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		return GetSubFolder(site.RootWeb.RootFolder, strFolderName, fEnsure);
	}

	public static SPFolder GetSubFolder(SPFolder parentFolder, string strFolderName, bool fEnsure)
	{
		if (parentFolder == null)
		{
			throw new ArgumentNullException("parentFolder");
		}
		if (string.IsNullOrEmpty(strFolderName))
		{
			throw new ArgumentNullException("strFolderName");
		}
		SPFolder folder = null;
		SPWeb parentWeb = parentFolder.ParentWeb;
		if (!TryGetFolderByUrl(parentWeb, SPUrlUtility.CombineUrl(parentFolder.ServerRelativeUrl, strFolderName), fCheckIfExists: true, out folder) && fEnsure)
		{
			SecurityUtilities.RunWithAllowUnsafeUpdates(parentWeb, delegate
			{
				folder = parentFolder.SubFolders.Add(strFolderName);
			});
		}
		return folder;
	}

	public static int GetFolderSubFolderCount(SPFolder folder)
	{
		if (folder == null)
		{
			throw new ArgumentNullException("folder");
		}
		return (int)folder.Properties["vti_foldersubfolderitemcount"];
	}

	public static bool ListHasFolders(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		if (list.HasExternalDataSource)
		{
			return false;
		}
		return GetFolderSubFolderCount(list.RootFolder) > 0;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator IEnumerable.GetEnumerator()
	{
		return new SPFolderEnumerator(this);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator<SPFolder> IEnumerable<SPFolder>.GetEnumerator()
	{
		return new SPFolderEnumerator(this);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<SPListItem> GetEnumerator()
	{
		return new SPFolderEnumerator(this);
	}

	private void GatherFolderItemsFromQuery(ContentIterator ci, string strQuery, bool filterDocumentSets)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = strQuery;
		sPQuery.RowLimit = (string.IsNullOrEmpty(m_strViewFields) ? 200u : 2000u);
		sPQuery.ViewAttributes = "Scope=\"RecursiveAll\"";
		sPQuery.ViewFields = m_strViewFields;
		sPQuery.ViewFieldsOnly = m_fViewFieldsOnly;
		if (m_fMeetingWorkspace)
		{
			sPQuery.MeetingInstanceId = -2;
		}
		ci.ProcessListItems(List, sPQuery, delegate(SPListItemCollection items)
		{
			ci.ProcessItems(items, fIncludeFolderItems: true, delegate(SPListItem item)
			{
				if ((!filterDocumentSets || !item.ContentTypeId.IsChildOf(ContentTypeIds.DocumentSet)) && !item.ContentTypeId.IsChildOf(ContentTypeIds.VideoSet) && !item.ContentTypeId.IsChildOf(ContentTypeIds.EduFolder))
				{
					string text = SPUrlUtility.CombineUrl(item.Web.ServerRelativeUrl, item.Url);
					m_folders[text + "/"] = item;
				}
			}, null);
		}, null);
	}

	private void EnsureFolderHierarchy()
	{
		if (m_folders != null || m_throttledEx != null)
		{
			return;
		}
		if (m_hierarchyParent == null)
		{
			m_folders = new SortedList<string, SPListItem>(50, StringComparer.OrdinalIgnoreCase);
			ContentIterator ci = new ContentIterator();
			if (!m_fMeetingWorkspace && ContentIterator.ListHasIndexedContentType(List))
			{
				foreach (SPContentType contentType in List.ContentTypes)
				{
					if (contentType.Id.IsChildOf(SPBuiltInContentTypeId.Folder) && (m_fIncludeDocsets || !contentType.Id.IsChildOf(ContentTypeIds.DocumentSet)))
					{
						GatherFolderItemsFromQuery(ci, ContentIterator.ItemsOfContentTypeQuery(contentType.Name), filterDocumentSets: false);
					}
				}
			}
			else
			{
				try
				{
					GatherFolderItemsFromQuery(ci, QueryForFolders, !m_fIncludeDocsets);
				}
				catch (SPQueryThrottledException throttledEx)
				{
					ULS.SendTraceTag(1651863859u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, "SPFolderHierarchy.EnsureFolderHierarchy: Throttling exception gathering folders for {0}", FolderUrl);
					m_throttledEx = throttledEx;
				}
			}
			m_folderEndIndex = m_folders.Count;
			return;
		}
		RootHierarchy.EnsureFolderHierarchy();
		m_throttledEx = RootHierarchy.m_throttledEx;
		if (m_throttledEx != null)
		{
			if (!TryGetFolderByUrl(List.ParentWeb, FolderUrl, out var folder))
			{
				throw new DirectoryNotFoundException(FolderUrl);
			}
			try
			{
				m_foldersThrottledFallback = folder.SubFolders;
				m_strFolderWebRelativeUrl = folder.Url;
				m_folderStartIndex = 0;
				m_folderEndIndex = m_foldersThrottledFallback.Count;
				ULS.SendTraceTag(1651863860u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "SPFolderHierarchy.EnsureFolderHierarchy: Fetched {0} folders via throttled fallback for folder {1}", m_folderEndIndex, FolderUrl);
				return;
			}
			catch (SPQueryThrottledException exInner)
			{
				ThrowThrottledException(FolderUrl, exInner);
				return;
			}
		}
		bool flag = string.Compare(FolderUrl, RootHierarchy.FolderUrl, StringComparison.OrdinalIgnoreCase) == 0;
		m_folders = RootHierarchy.Folders;
		IList<string> keys = m_folders.Keys;
		int count = keys.Count;
		if (flag)
		{
			m_strFolderWebRelativeUrl = RootHierarchy.FolderWebRelativeUrl;
			m_folderStartIndex = 0;
			m_folderEndIndex = count;
			return;
		}
		string text = FolderUrl + "/";
		int num = m_folders.IndexOfKey(text);
		if (num < 0)
		{
			throw new DirectoryNotFoundException(FolderUrl);
		}
		m_strFolderWebRelativeUrl = m_folders[text].Url;
		checked
		{
			m_folderStartIndex = num + 1;
			m_folderEndIndex = m_folderStartIndex;
			while (m_folderEndIndex < count && keys[m_folderEndIndex].StartsWith(text, StringComparison.OrdinalIgnoreCase))
			{
				m_folderEndIndex++;
			}
		}
	}

	internal static bool IsInsideDocSetOrChildContentType(SPFolder parentFolder, SPList currentList, out bool isInsideVideoSet, out SPFolder docSetRootFolder)
	{
		if (parentFolder == null)
		{
			throw new ArgumentNullException("parentFolder");
		}
		if (currentList == null)
		{
			throw new ArgumentNullException("currentList");
		}
		string serverRelativeUrl = currentList.RootFolder.ServerRelativeUrl;
		SPFolder sPFolder = parentFolder;
		bool result = false;
		isInsideVideoSet = false;
		docSetRootFolder = null;
		while (sPFolder != null && !string.IsNullOrEmpty(sPFolder.ServerRelativeUrl) && !sPFolder.ServerRelativeUrl.Equals(serverRelativeUrl, StringComparison.OrdinalIgnoreCase))
		{
			if (sPFolder.Item != null && sPFolder.Item.ContentTypeId.IsChildOf(ContentTypeIds.DocumentSet))
			{
				docSetRootFolder = sPFolder;
				result = true;
				isInsideVideoSet = sPFolder.Item.ContentTypeId.IsChildOf(ContentTypeIds.VideoSet);
				break;
			}
			sPFolder = sPFolder.ParentFolder;
		}
		return result;
	}
}
