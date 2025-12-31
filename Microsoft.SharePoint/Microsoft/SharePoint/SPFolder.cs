using System;
using System.Collections;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint;

/// <summary>Represents a folder on a SharePoint Web site.</summary>
[ClientCallableType(Name = "Folder", ServerTypeId = "{dbe8175a-505d-4eff-bec4-6c809709808b}", FactoryType = typeof(SPObjectFactory), ObjectUrlPathPropertyName = "Microsoft.SharePoint.SPObjectUrlPath.GetUrlPath", EntityKeyPropertyNames = "ServerRelativeUrl", PatchUpdateMethodClientName = "Update", PutUpdateMethodClientName = "Update", DeleteMethodClientName = "DeleteObject", ObjectIdentityPropertyName = "CanonicalId", SampleUrl = "{apiroot}/web/folders/getbyurl({folderrelativeurl})", OnQueryingMethodName = "OnQuerying", OnRESTfulQueryingMethodName = "OnRESTfulQuerying")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableExcludeInterface(SubsetCallableExcludeMemberType.InternalInterface, ExcludeInterface = typeof(ISPFileSyncObject))]
[SubsetCallableExcludeInterface(SubsetCallableExcludeMemberType.InternalInterface, ExcludeInterface = typeof(ISPShareableByLinkObject))]
[SubsetCallableType]
public class SPFolder : ISPShareableByLinkObject, ISPFileSyncObject
{
	internal const string StorageMetricsPropertyName = "StorageMetrics";

	private SPFolderCollection m_Folders;

	private string m_strWebRelativeUrl;

	private readonly SPWeb m_Web;

	internal object[,] m_Files;

	internal int m_NumberOfFiles;

	internal object[,] m_SubFolders;

	internal int m_NumberOfSubFolders;

	internal bool m_bFilesAndFoldersInited;

	private Guid m_parentListId;

	private bool m_bFetchedListId;

	private Guid m_containingDocLibId;

	private bool m_bFetchedContainingDocLib;

	private SPDocumentLibrary m_doclib;

	private Hashtable m_FileRefDict;

	private string m_FieldList;

	private Guid m_uniqueId;

	internal int m_Index;

	private object m_PropertyArray;

	private Hashtable m_htProperties;

	private ISet<string> m_indexedPropertyKeys;

	private SPListItem m_Item;

	private string m_strRedirectUrl;

	private SPAudit m_Audit;

	private SPFileCollection m_fileCollection;

	private SPFolderCollection m_folderCollection;

	private SPList m_parentList;

	private SPBasePermissions m_basePerms;

	private SPAuditMaskType? m_auditMask = null;

	private SPStorageMetrics m_storageMetrics;

	private SPFolderPropertyValues m_allProps;

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPBasePermissions EffectiveRawPermissions
	{
		get
		{
			if (m_basePerms == SPBasePermissions.EmptyMask)
			{
				PropertiesCore(throwException: true);
			}
			if (m_basePerms == SPBasePermissions.EmptyMask)
			{
				ParentWeb.Request.GetSecurityInfo(ParentWeb.Url, Url, out var _, out var pEffectivePermMask, out var _, out var _);
				m_basePerms = (SPBasePermissions)pEffectivePermMask;
			}
			return m_basePerms | SPSecurity.PermissionsAdded.Permissions;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPAuditMaskType EffectiveAuditMask
	{
		get
		{
			if (!m_auditMask.HasValue)
			{
				uint pAuditFlags = 0u;
				GetDirNameLeafName(out var dirName, out var leafName);
				ParentWeb.Request.ReadAuditFlags(ParentWeb.Url, ParentWeb.Site.ID, dirName, leafName, 1, bEffectiveAuditMask: true, out pAuditFlags);
				m_auditMask = (SPAuditMaskType)pAuditFlags;
			}
			return m_auditMask.Value;
		}
	}

	[ClientCallable]
	public string ProgID => (string)Properties["vti_progid"];

	[ClientCallable]
	internal bool IsWOPIEnabled => SPWOPIHost.IsWOPIEnabled(string.Empty, ProgID, SPWOPIAction.Default);

	internal SPFolderCollection Folders
	{
		get
		{
			EnsureParentFolderCollection();
			return m_Folders;
		}
	}

	/// <summary>Gets the parent folder of the folder.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFolder" /> object that represents the parent folder.</returns>
	[ClientCallable]
	public SPFolder ParentFolder
	{
		get
		{
			if (m_Folders == null)
			{
				int num = Url.LastIndexOf('/');
				if (-1 == num)
				{
					return m_Web.RootFolder;
				}
				string strUrl = Url.Substring(0, num);
				return m_Web.GetFolder(strUrl);
			}
			return m_Folders.Folder;
		}
	}

	/// <summary>Gets the parent Web site of the folder.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the parent site.</returns>
	public SPWeb ParentWeb => m_Web;

	/// <summary>Gets the Web site-relative URL of the folder.</summary>
	/// <returns>A string that contains the URL.</returns>
	public string Url
	{
		get
		{
			EnsureWebRelativeUrl();
			return m_strWebRelativeUrl;
		}
	}

	/// <summary>Gets the unique ID of the folder.  </summary>
	/// <returns>A System.Guid that identifies the folder in the form: "rid:{00000000-0000-0000-0000-000000000000}". </returns>
	[ClientCallable]
	public Guid UniqueId
	{
		get
		{
			if (m_htProperties != null)
			{
				string g = m_htProperties["vti_replid"].ToString().Substring(4);
				return new Guid(g);
			}
			EnsureUniqueId();
			return m_uniqueId;
		}
	}

	internal string ETag => (string)Properties["vti_etag"];

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InternalInterface)]
	string ISPFileSyncObject.ETag
	{
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InternalInterface)]
		get
		{
			return ETag;
		}
	}

	/// <summary>Gets the number of direct children, including subfolders, in this folder.</summary>
	/// <returns>Returns a <see cref="T:System.Int32" /> representing the number of items contained in this folder.</returns>
	[ClientCallable]
	public int ItemCount
	{
		get
		{
			ThrowIfNullProperties();
			return (int)Properties["vti_folderitemcount"];
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true, SetProperty = false)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPStorageMetrics StorageMetrics
	{
		get
		{
			if (m_storageMetrics == null)
			{
				ThrowIfNullProperties();
				m_storageMetrics = new SPStorageMetrics(Convert.ToInt64(Properties["vti_storagemetricstotalsize"], CultureInfo.InvariantCulture), (Properties["vti_storagemetricslastmodified"] == null) ? DateTime.MinValue : DateTime.SpecifyKind((DateTime)Properties["vti_storagemetricslastmodified"], DateTimeKind.Utc), Convert.ToInt64(Properties["vti_storagemetricstotalfilestreamsize"], CultureInfo.InvariantCulture), Convert.ToInt64(Properties["vti_storagemetricstotalfilecount"], CultureInfo.InvariantCulture));
			}
			return m_storageMetrics;
		}
	}

	/// <summary>Gets the name of the folder.</summary>
	/// <returns>A string that contains the name.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 256)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string Name => Path.GetFileName(Url);

	/// <summary>Gets the server-relative URL of the folder.</summary>
	/// <returns>A string that contains the URL.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.ServerRelativeUrl)]
	[ClientCallable]
	public string ServerRelativeUrl
	{
		get
		{
			if (m_Web.ServerRelativeUrl == "/")
			{
				return m_Web.ServerRelativeUrl + Url;
			}
			return m_Web.ServerRelativeUrl + "/" + Url;
		}
	}

	internal string CanonicalId => SPObjectFactory.GetFolderCanonicalId(this);

	/// <summary>Gets or sets the URL to which users are redirected when they browse to the folder. </summary>
	/// <returns>A string that contains the URL to which users are redirected. For a wiki site, the string specifies a site-relative URL, for example, MyWikiFolder/MyWelcomePage.aspx, but for a wiki library, the string specifies a folder-relative URL, for example, MyWelcome.aspx.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string WelcomePage
	{
		get
		{
			ThrowIfNullProperties();
			if (m_strRedirectUrl == null)
			{
				string text = (string)Properties["vti_welcomepage"];
				if (text == null)
				{
					text = string.Empty;
				}
				m_strRedirectUrl = text;
			}
			return m_strRedirectUrl;
		}
		set
		{
			string text = null;
			if (ParentWeb.DoesUserHavePermissions(SPBasePermissions.ManageWeb) && !ParentWeb.DoesUserHavePermissions(SPBasePermissions.AddAndCustomizePages))
			{
				using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.AddAndCustomizePages))
				{
					WelcomePage = value;
					Update();
					return;
				}
			}
			if (value != null && value != string.Empty)
			{
				bool flag = false;
				int num = int.MaxValue;
				int num2 = int.MaxValue;
				int num3 = value.IndexOf("..");
				if (num3 > 0)
				{
					int num4 = value.IndexOf('?');
					if (num4 >= 0)
					{
						num = num4;
					}
					if (num3 < num)
					{
						num4 = value.IndexOf('#');
						if (num4 >= 0)
						{
							num2 = num4;
						}
					}
				}
				if (num3 < 0 || num3 > num || num3 > num2)
				{
					bool isFullUrl = false;
					text = Microsoft.SharePoint.WebPartPages.Utility.CanonicalizeFullOrRelativeUrl(value, includeQueryString: true, out isFullUrl);
					if (!isFullUrl && text[0] != '/')
					{
						flag = true;
					}
				}
				if (!flag)
				{
					throw new ArgumentException(SPResource.GetString("InvalidWelcomePage"));
				}
			}
			else
			{
				text = string.Empty;
			}
			Properties["vti_welcomepage"] = text;
			m_strRedirectUrl = text;
		}
	}

	/// <summary>Gets the collection of all files contained in the folder.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFileCollection" /> object that represents the files.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPFileCollection Files
	{
		get
		{
			if (m_fileCollection == null)
			{
				m_fileCollection = new SPFileCollection(m_Web, this);
			}
			return m_fileCollection;
		}
	}

	/// <summary>Gets the collection of subfolders contained within the folder.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFolderCollection" /> object that represents the subfolders.</returns>
	[ClientCallable(Name = "Folders")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	public SPFolderCollection SubFolders
	{
		get
		{
			if (m_folderCollection == null)
			{
				m_folderCollection = new SPFolderCollection(m_Web, this);
			}
			return m_folderCollection;
		}
	}

	/// <summary>Gets the document library that contains the folder, if one exists.</summary>
	/// <returns>The GUID for the document library.</returns>
	public Guid ContainingDocumentLibrary
	{
		get
		{
			if (!m_bFetchedContainingDocLib)
			{
				string containingList = m_Web.Request.GetContainingList(m_Web.Url, Url, bFile: false, bIsDocLib: true);
				if (string.IsNullOrEmpty(containingList))
				{
					m_containingDocLibId = Guid.Empty;
				}
				else
				{
					m_containingDocLibId = new Guid(containingList);
				}
				m_bFetchedContainingDocLib = true;
			}
			return m_containingDocLibId;
		}
	}

	public bool RequiresCheckout => DocumentLibrary?.ForceCheckout ?? false;

	public SPDocumentLibrary DocumentLibrary
	{
		get
		{
			if (m_doclib == null)
			{
				Guid containingDocumentLibrary = ContainingDocumentLibrary;
				if (containingDocumentLibrary == Guid.Empty)
				{
					m_doclib = null;
				}
				else
				{
					m_doclib = ParentWeb.Lists.GetListById(containingDocumentLibrary, bThrowException: false) as SPDocumentLibrary;
				}
			}
			return m_doclib;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the folder exists.</summary>
	/// <returns>true if the folder exists; otherwise, false.</returns>
	[ClientCallable]
	public bool Exists
	{
		get
		{
			bool flag = false;
			try
			{
				Hashtable hashtable = PropertiesCore(throwException: false);
				return hashtable != null;
			}
			catch
			{
				return false;
			}
		}
	}

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPListItem" /> object corresponding to the folder, if the folder belongs to a document library.  </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItem" /> object corresponding to the folder.</returns>
	[ClientCallable(Name = "ListItemAllFields")]
	public SPListItem Item
	{
		get
		{
			if (m_Item == null)
			{
				if (m_Folders == null)
				{
					m_Item = m_Web.GetItem(ServerRelativeUrl, false, false, false);
				}
				else
				{
					m_Item = m_Folders.Folder.GetItem(ServerRelativeUrl);
				}
			}
			return m_Item;
		}
	}

	/// <summary>Gets a hash table that contains metadata for the folder.</summary>
	/// <returns>A System.Collections.Hashtable object that contains the metadata.</returns>
	public Hashtable Properties => PropertiesCore(throwException: false);

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal ISet<string> IndexedPropertyKeys
	{
		get
		{
			if (m_indexedPropertyKeys == null)
			{
				m_indexedPropertyKeys = SPUtilityInternal.GetIndexedPropertyKeys(Properties);
			}
			return m_indexedPropertyKeys;
		}
	}

	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableProperty(Name = "Properties")]
	internal SPPropertyValues Properties_Client
	{
		get
		{
			ThrowIfNullProperties();
			if (m_allProps == null)
			{
				m_allProps = new SPFolderPropertyValues(this);
			}
			return m_allProps;
		}
	}

	/// <summary>Gets the auditing object associated with the folder.  </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPAudit" /> object associated with the folder.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPAudit Audit
	{
		get
		{
			if (m_Audit == null)
			{
				m_Audit = new SPAudit(m_Web, (m_Web.ServerRelativeUrl == "/") ? ("/" + Url) : (m_Web.ServerRelativeUrl + "/" + Url), SPAuditItemType.Folder, this);
			}
			return m_Audit;
		}
	}

	[ClientCallable]
	public DateTime TimeLastModified
	{
		get
		{
			ThrowIfNullProperties();
			return DateTime.SpecifyKind((DateTime)Properties["vti_timelastmodified"], DateTimeKind.Utc);
		}
	}

	[ClientCallable]
	public DateTime TimeCreated
	{
		get
		{
			ThrowIfNullProperties();
			return DateTime.SpecifyKind((DateTime)Properties["vti_timecreated"], DateTimeKind.Utc);
		}
	}

	/// <summary>Gets the ID for the parent list of the folder.</summary>
	/// <returns>A System.Guid object that identifies the folder.</returns>
	public Guid ParentListId
	{
		get
		{
			if (!m_bFetchedListId)
			{
				string containingList = m_Web.Request.GetContainingList(m_Web.Url, Url, bFile: false, bIsDocLib: false);
				if (string.IsNullOrEmpty(containingList))
				{
					m_parentListId = Guid.Empty;
				}
				else
				{
					m_parentListId = new Guid(containingList);
				}
				m_bFetchedListId = true;
			}
			return m_parentListId;
		}
	}

	internal SPList ParentList
	{
		get
		{
			if (m_parentList != null)
			{
				return m_parentList;
			}
			m_parentList = m_Web.Lists[ParentListId];
			return m_parentList;
		}
	}

	internal SPList ParentListNoThrow
	{
		get
		{
			if (m_parentList != null)
			{
				return m_parentList;
			}
			m_parentList = m_Web.Lists.GetListById(ParentListId, bThrowException: false);
			return m_parentList;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InterfaceType)]
	public IList<SPContentType> UniqueContentTypeOrder
	{
		get
		{
			if (ParentListId == Guid.Empty)
			{
				throw new InvalidOperationException();
			}
			ThrowIfNullProperties();
			string ids = (string)Properties["vti_contenttypeorder"];
			return GetContentTypes(ids);
		}
		set
		{
			if (ParentListId == Guid.Empty)
			{
				throw new InvalidOperationException();
			}
			if (value == null)
			{
				Properties["vti_contenttypeorder"] = null;
				return;
			}
			if (value.Count == 0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			StringBuilder stringBuilder = new StringBuilder();
			List<SPContentType> list = new List<SPContentType>();
			foreach (SPContentType item in value)
			{
				SPContentType sPContentType = ParentList.ContentTypes[item.Id];
				if (sPContentType == null || !sPContentType.IsAllowedInContentTypeOrder)
				{
					throw new ArgumentOutOfRangeException("value");
				}
				if (list.Contains(sPContentType))
				{
					throw new ArgumentOutOfRangeException("value");
				}
				list.Add(sPContentType);
				if (stringBuilder.Length > 0)
				{
					stringBuilder.Append(",");
				}
				stringBuilder.Append(sPContentType.Id.ToString());
			}
			if (ServerRelativeUrl == ParentList.RootFolderUrl)
			{
				ParentList.ContentTypes.Reorder(list);
			}
			Properties["vti_contenttypeorder"] = stringBuilder.ToString();
			m_Web.ResetContentTypeOrderCache();
		}
	}

	[ClientCallableProperty(Name = "UniqueContentTypeOrder", ExcludeFromDefaultRetrieve = true)]
	internal IList<SPContentTypeId> UniqueContentTypeOrder_Client
	{
		get
		{
			IList<SPContentType> uniqueContentTypeOrder = UniqueContentTypeOrder;
			if (uniqueContentTypeOrder == null)
			{
				return null;
			}
			List<SPContentTypeId> list = new List<SPContentTypeId>();
			foreach (SPContentType item in uniqueContentTypeOrder)
			{
				list.Add(item.Id);
			}
			return list;
		}
		[ClientCallableExceptionConstraint(FixedId = "4", Condition = "Operation is not valid due to the current state of the object.", ErrorType = typeof(InvalidOperationException))]
		set
		{
			if (ParentListId == Guid.Empty)
			{
				throw new InvalidOperationException();
			}
			if (value == null)
			{
				Properties["vti_contenttypeorder"] = null;
				return;
			}
			if (value.Count == 0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			List<SPContentType> list = null;
			if (value != null)
			{
				list = new List<SPContentType>();
				foreach (SPContentTypeId item in value)
				{
					list.Add(ParentList.ContentTypes[item]);
				}
			}
			UniqueContentTypeOrder = list;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InterfaceType)]
	public IList<SPContentType> ContentTypeOrder
	{
		get
		{
			if (ParentListId == Guid.Empty)
			{
				throw new InvalidOperationException(SPResource.GetString("NotInList"));
			}
			IList<SPContentType> list = null;
			if (m_htProperties != null)
			{
				list = UniqueContentTypeOrder;
			}
			if (list == null || list.Count == 0)
			{
				string pbstrContentTypeOrder = m_Web.GetContentTypeOrder(ServerRelativeUrl);
				if (pbstrContentTypeOrder != null)
				{
					if (pbstrContentTypeOrder.Length == 0)
					{
						return ParentList.DefaultContentTypeOrder;
					}
					list = GetContentTypes(pbstrContentTypeOrder);
				}
				else
				{
					try
					{
						m_Web.Request.GetFolderContentTypeOrder(m_Web.Url, ServerRelativeUrl.Substring(1), out pbstrContentTypeOrder);
					}
					catch (Exception)
					{
					}
					if (pbstrContentTypeOrder != null)
					{
						list = GetContentTypes(pbstrContentTypeOrder);
					}
				}
			}
			if (list == null || list.Count == 0)
			{
				list = ParentList.DefaultContentTypeOrder;
			}
			return list;
		}
	}

	[ClientCallableProperty(Name = "ContentTypeOrder", ExcludeFromDefaultRetrieve = true)]
	internal IList<SPContentTypeId> ContentTypeOrder_Client
	{
		get
		{
			IList<SPContentType> contentTypeOrder = ContentTypeOrder;
			if (contentTypeOrder == null)
			{
				return null;
			}
			List<SPContentTypeId> list = new List<SPContentTypeId>();
			foreach (SPContentType item in contentTypeOrder)
			{
				list.Add(item.Id);
			}
			return list;
		}
	}

	SPWeb ISPShareableByLinkObject.Web
	{
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
		get
		{
			return ParentWeb;
		}
	}

	bool ISPShareableByLinkObject.IsContainer
	{
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
		get
		{
			return true;
		}
	}

	internal SPFolder(SPFolderCollection folders, int index)
	{
		m_Folders = folders;
		m_Index = index;
		m_strWebRelativeUrl = (string)m_Folders.Folder.m_SubFolders[0, m_Index];
		m_Web = folders.Web;
		m_uniqueId = Guid.Empty;
	}

	internal SPFolder(SPWeb web, string strUrl)
		: this(web, strUrl, bServerRel: false, Guid.Empty)
	{
	}

	internal SPFolder(SPWeb web, Guid uniqueId)
		: this(web, null, bServerRel: false, uniqueId)
	{
	}

	internal SPFolder(SPWeb web, string strUrl, bool bServerRel)
		: this(web, strUrl, bServerRel, Guid.Empty)
	{
	}

	internal SPFolder(SPWeb web, string strUrl, bool bServerRel, Guid uniqueId)
	{
		m_Index = -1;
		m_Web = web;
		if (bServerRel && strUrl != null)
		{
			m_strWebRelativeUrl = m_Web.GetWebRelativeUrlFromUrl(strUrl);
		}
		else
		{
			m_strWebRelativeUrl = strUrl;
		}
		m_uniqueId = uniqueId;
	}

	internal static string BuildETag(Guid docId, int docVersion)
	{
		return SPFile.BuildETag(docId, docVersion, ETagFlags.fetNone);
	}

	[ClientCallable]
	public SPChangeCollection GetListItemChanges([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPChangeQuery query)
	{
		if (ParentList == null)
		{
			throw new NotSupportedException();
		}
		SPListItem item = Item;
		if ((item != null && item.DoesUserHavePermissions(SPBasePermissions.OpenItems)) || (item == null && ParentList.DoesUserHavePermissions(SPBasePermissions.OpenItems)))
		{
			string text = ParentWeb.GetServerRelativeUrlFromUrl(Url);
			if (text.StartsWith("/", StringComparison.InvariantCulture))
			{
				text = text.Substring(1);
			}
			query.PathLike = text;
			SPChangeCollection sPChangeCollection = new SPChangeCollection(ParentList, query);
			sPChangeCollection.RequireSecurityTrim = true;
			query.PathLike = string.Empty;
			return sPChangeCollection;
		}
		throw new UnauthorizedAccessException();
	}

	private void GetDirNameLeafName(out string dirName, out string leafName)
	{
		string fullOrRelativeUri = SPUtility.ServerRelativeUrlForStore(ParentWeb.GetServerRelativeUrlFromUrl(Url, includeQueryString: false, canonicalizeUrl: false));
		Microsoft.SharePoint.WebPartPages.Utility.SplitUrl(fullOrRelativeUri, out dirName, out leafName);
	}

	internal bool CheckExists()
	{
		bool flag = false;
		try
		{
			string url = Url;
			Guid uniqueId = UniqueId;
			return url != null && uniqueId != Guid.Empty;
		}
		catch (Exception)
		{
			return false;
		}
	}

	internal bool CheckPermissions(SPBasePermissions mask)
	{
		return (EffectiveRawPermissions & mask) == mask;
	}

	internal void InitializeItem(SPListItem item)
	{
		if (m_Item == null && item != null)
		{
			m_Item = item;
		}
	}

	internal Hashtable PropertiesCore(bool throwException)
	{
		if (m_htProperties == null)
		{
			SPBasePermissions permMask = SPBasePermissions.EmptyMask;
			if (m_Folders == null)
			{
				m_PropertyArray = m_Web.GetFileOrFolderProperties(Url, (ListDocsFlags)8200, throwException, out permMask);
			}
			else
			{
				m_PropertyArray = m_Folders.Folder.m_SubFolders[1, m_Index];
				if (m_PropertyArray == m_Folders.Folder.m_SubFolders)
				{
					m_PropertyArray = m_Web.GetFileOrFolderProperties(Url, ListDocsFlags.ListDocsFlags_Folders, throwException, out permMask);
					if (m_PropertyArray != null)
					{
						m_Folders.Folder.m_SubFolders[1, m_Index] = m_PropertyArray;
					}
				}
				else if (m_Folders.Folder.m_SubFolders[2, m_Index] != null)
				{
					permMask = (SPBasePermissions)m_Folders.Folder.m_SubFolders[2, m_Index];
				}
			}
			if (m_PropertyArray != null)
			{
				m_htProperties = SPUtility.HashtableFromArray(m_PropertyArray);
			}
			m_basePerms = permMask;
		}
		return m_htProperties;
	}

	public void AddProperty(object key, object value)
	{
		Properties.Add(key, value);
	}

	public void DeleteProperty(object key)
	{
		Properties.Remove(key);
	}

	public void SetProperty(object key, object value)
	{
		Properties[key] = value;
	}

	public object GetProperty(object key)
	{
		return Properties[key];
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InternalInterface)]
	void ISPFileSyncObject.Update(string matchingETag, Guid originatorId, out string newETag)
	{
		UpdateInternal(useIncomingLastModifiedTime: true, matchingETag, originatorId, out newETag);
	}

	/// <summary>Updates the database with changes made to the folder.  </summary>
	[ClientCallable]
	public void Update()
	{
		string newETag = null;
		UpdateInternal(useIncomingLastModifiedTime: false, null, Guid.Empty, out newETag);
	}

	private void UpdateInternal(bool useIncomingLastModifiedTime, string matchingETag, Guid originatorId, out string newETag)
	{
		newETag = null;
		if (m_htProperties != null)
		{
			if (m_indexedPropertyKeys != null)
			{
				SPUtilityInternal.SetIndexedPropertyKeys(m_htProperties, m_indexedPropertyKeys);
			}
			SPUtility.UpdateArrayFromHashtable(ref m_PropertyArray, m_htProperties);
			try
			{
				byte piLevel = 0;
				m_Web.Request.UpdateFileOrFolderProperties(m_Web.Url, Url, null, m_PropertyArray, fMigrationSemantics: false, fSystemUpdate: false, useIncomingLastModifiedTime, fIncrementItemVersion: true, matchingETag, ref originatorId, out newETag, out piLevel);
			}
			finally
			{
				DirtyThisFolderObject();
			}
		}
	}

	internal void UpdateOnImport()
	{
		if (m_htProperties != null)
		{
			SPUtility.UpdateArrayFromHashtable(ref m_PropertyArray, m_htProperties);
			try
			{
				byte piLevel = 0;
				string pbNewETag = null;
				Guid pgOriginatorId = Guid.Empty;
				m_Web.Request.UpdateFileOrFolderProperties(m_Web.Url, Url, null, m_PropertyArray, fMigrationSemantics: true, fSystemUpdate: false, fUseIncomingLastModifiedTime: false, fIncrementItemVersion: true, null, ref pgOriginatorId, out pbNewETag, out piLevel);
			}
			finally
			{
				DirtyThisFolderObject();
			}
		}
	}

	private void EnsureParentFolderCollection()
	{
		if (m_Folders == null)
		{
			m_Folders = ParentFolder.Folders;
			m_Index = m_Folders[Url].m_Index;
		}
	}

	internal void InitializeProperties(object metainfo, SPBasePermissions permMask)
	{
		m_PropertyArray = metainfo;
		m_htProperties = SPUtility.HashtableFromArray(m_PropertyArray);
		m_basePerms = permMask;
		m_uniqueId = new Guid(m_htProperties["vti_replid"].ToString().Substring(4));
	}

	internal void EnsureFileFolderData()
	{
		if (!m_bFilesAndFoldersInited)
		{
			uint dwNumberOfFiles = 0u;
			uint dwNumberOfFolders = 0u;
			m_Web.GetFileAndFolderProperties(Url, ref m_Files, ref m_SubFolders, ref dwNumberOfFiles, ref dwNumberOfFolders);
			m_NumberOfFiles = (int)dwNumberOfFiles;
			m_NumberOfSubFolders = (int)dwNumberOfFolders;
			m_bFilesAndFoldersInited = true;
		}
	}

	/// <summary>Returns the relative URL of the folder based on the parent Web site.</summary>
	/// <returns>A string that contains the URL.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return Url;
	}

	/// <summary>Moves the folder and its contents to a new folder at the specified URL.</summary>
	/// <param name="strNewUrl">A string that specifies the URL for the new folder.</param>
	public void MoveTo(string strNewUrl)
	{
		MoveCopyInternal(strNewUrl, bIsCopy: false, null, Guid.Empty, out var _);
	}

	[ClientCallable(Name = "MoveTo")]
	internal void MoveTo_Client(string newUrl)
	{
		if (string.IsNullOrEmpty(newUrl))
		{
			throw SPUtility.GetStandardArgumentNullException("newUrl");
		}
		MoveTo(newUrl);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InternalInterface)]
	void ISPFileSyncObject.MoveTo(string newUrl, string etagMatch, Guid originatorId, out string newETag)
	{
		MoveCopyInternal(newUrl, bIsCopy: false, etagMatch, originatorId, out newETag);
	}

	/// <summary>Copies the folder and its contents into a new folder at the specified URL.</summary>
	/// <param name="strNewUrl">A string that specifies the URL for the new folder.</param>
	public void CopyTo(string strNewUrl)
	{
		MoveCopyInternal(strNewUrl, bIsCopy: true, null, Guid.Empty, out var _);
	}

	private void MoveCopyInternal(string strNewUrl, bool bIsCopy, string etagMatch, Guid originatorId, out string newETag)
	{
		string webRelativeUrlFromUrl = m_Web.GetWebRelativeUrlFromUrl(strNewUrl);
		try
		{
			m_Web.Request.MoveUrl(m_Web.Url, Url, webRelativeUrlFromUrl, bIsCopy ? MoveUrlFlags.IsCopy : ((MoveUrlFlags)0), etagMatch, ref originatorId, out newETag);
			if (!bIsCopy)
			{
				m_strWebRelativeUrl = webRelativeUrlFromUrl;
				m_uniqueId = Guid.Empty;
			}
		}
		finally
		{
			if (!bIsCopy)
			{
				DirtyThisFolderObject();
			}
			else
			{
				DirtyFolderCollection();
			}
		}
	}

	private void DirtyFolderCollection()
	{
		if (m_Folders != null)
		{
			m_Folders.SetParentFolderAsDirty();
			m_Folders = null;
			m_Index = -1;
		}
		DirtyThisFolderObject();
	}

	internal void DirtyThisFolderObject()
	{
		if (m_Folders != null)
		{
			m_Folders.Folder.m_SubFolders[1, m_Index] = m_Folders.Folder.m_SubFolders;
		}
		m_bFetchedContainingDocLib = false;
		m_doclib = null;
		m_bFetchedListId = false;
		m_bFilesAndFoldersInited = false;
		m_PropertyArray = null;
		m_htProperties = null;
		m_indexedPropertyKeys = null;
		m_Item = null;
		m_strRedirectUrl = null;
		m_basePerms = SPBasePermissions.EmptyMask;
		m_auditMask = null;
	}

	private Guid DeleteCore(DeleteOp deleteOp, bool deleteOnlyIfEmpty, string etagMatch, Guid originatorId)
	{
		try
		{
			DeleteFlags delFlags = (deleteOnlyIfEmpty ? DeleteFlags.DelFlag_DeleteOnlyIfEmpty : DeleteFlags.DelFlag_None);
			m_Web.Request.DeleteUrl(m_Web.Url, Url, delFlags, etagMatch, (uint)deleteOp, ref originatorId, out var pgDeleteTransactionId);
			return pgDeleteTransactionId;
		}
		finally
		{
			DirtyFolderCollection();
		}
	}

	/// <summary>Deletes the folder.  </summary>
	[ClientCallableMethod(Name = "DeleteObject", RemoveThisObjectFromParentCollection = true)]
	public void Delete()
	{
		DeleteCore(DeleteOp.Delete, deleteOnlyIfEmpty: false, null, Guid.Empty);
	}

	/// <summary>Sends the folder to the recycle bin.</summary>
	/// <returns>A System.Guid that represents the transaction ID of the delete transaction.</returns>
	[ClientCallableMethod(RemoveThisObjectFromParentCollection = true)]
	public Guid Recycle()
	{
		return DeleteCore(DeleteOp.Recycle, deleteOnlyIfEmpty: false, null, Guid.Empty);
	}

	internal void TryRecycle(bool deleteOnlyIfEmpty, string etagMatch, Guid originatorId)
	{
		DeleteCore(DeleteOp.TryRecycle, deleteOnlyIfEmpty, etagMatch, originatorId);
	}

	internal string GetUniqueFilename(string filename, string uniquifierPrefix, string uniquifierSuffix)
	{
		if (uniquifierPrefix == null)
		{
			throw SPUtility.GetStandardArgumentNullException("uniquifierPrefix");
		}
		if (uniquifierSuffix == null)
		{
			throw SPUtility.GetStandardArgumentNullException("uniquifierSuffix");
		}
		if (uniquifierPrefix.Length > SPConstants.MaxFileNameUniquifierPrefixSuffixLength)
		{
			throw SPUtility.GetStandardArgumentException("uniquifierPrefix");
		}
		if (uniquifierSuffix.Length > SPConstants.MaxFileNameUniquifierPrefixSuffixLength)
		{
			throw SPUtility.GetStandardArgumentException("uniquifierSuffix");
		}
		m_Web.Request.GetUniqueFilename(ServerRelativeUrl.TrimStart('/'), uniquifierPrefix, uniquifierSuffix, ref filename);
		return filename;
	}

	private void InitializeCorrespondingItems(params string[] fields)
	{
		string text = "";
		if (fields != null && fields.Length > 0)
		{
			foreach (string text2 in fields)
			{
				if (text2 != null)
				{
					text += text2;
				}
			}
		}
		if (m_FieldList != text)
		{
			if (m_FileRefDict != null)
			{
				ULS.SendTraceTag(942957170u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPFolder.InitializeCorrespondingItems: hash table invalidated");
			}
			m_FieldList = text;
			m_FileRefDict = null;
		}
		if (m_FileRefDict != null)
		{
			return;
		}
		string viewFields = null;
		string containingList = m_Web.Request.GetContainingList(m_Web.Url, Url, bFile: false, bIsDocLib: false);
		if (string.IsNullOrEmpty(containingList))
		{
			throw new SPException(SPResource.GetString("NotInList"));
		}
		SPList sPList = m_Web.Lists[new Guid(containingList)];
		if (fields != null && fields.Length > 0)
		{
			StringBuilder stringBuilder = new StringBuilder();
			foreach (string text3 in fields)
			{
				if (text3 != null)
				{
					stringBuilder.Append("<FieldRef Name=\"" + text3 + "\"/>");
				}
			}
			foreach (SPField field in sPList.Fields)
			{
				bool flag = false;
				foreach (string text4 in fields)
				{
					if (text4 == field.InternalName)
					{
						flag = true;
						break;
					}
				}
				if (!flag && field.MustFetchByDefault)
				{
					stringBuilder.Append("<FieldRef Name=\"");
					stringBuilder.Append(field.InternalName);
					stringBuilder.Append("\"/>");
				}
			}
			viewFields = stringBuilder.ToString();
		}
		SPQuery sPQuery = new SPQuery();
		sPQuery.Folder = this;
		sPQuery.ViewAttributes = "ModerationType=\"Moderator\"";
		sPQuery.ViewFields = viewFields;
		SPListItemCollection items = sPList.GetItems(sPQuery);
		m_FileRefDict = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
		foreach (SPListItem item in items)
		{
			m_FileRefDict[item["FileRef"].ToString()] = item;
		}
	}

	private void EnsureWebRelativeUrl()
	{
		if (m_strWebRelativeUrl != null)
		{
			return;
		}
		using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.ReadOnlyNoPermissionCheck, m_Web))
		{
			using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetUrlDocId(m_Web.Site.ID, m_Web.ID, m_uniqueId))
			{
				using SqlDataReader sqlDataReader = m_Web.Site.SqlSession.ExecuteReader(sPSqlCommand);
				if (sqlDataReader.Read())
				{
					string text = sqlDataReader.GetString(0);
					string text2 = sqlDataReader.GetString(1);
					if (text.Length == 0)
					{
						m_strWebRelativeUrl = m_Web.GetWebRelativeUrlFromUrl("/" + text2, includeQueryString: true, canonicalizeUrl: false);
					}
					else
					{
						m_strWebRelativeUrl = m_Web.GetWebRelativeUrlFromUrl("/" + text + "/" + text2, includeQueryString: true, canonicalizeUrl: false);
					}
				}
			}
			if (m_strWebRelativeUrl == null)
			{
				throw new FileNotFoundException();
			}
		}
	}

	private void EnsureUniqueId()
	{
		if (m_uniqueId != Guid.Empty)
		{
			return;
		}
		using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.ReadOnlyNoPermissionCheck, m_Web))
		{
			string fullOrRelativeUri = SPUtility.ServerRelativeUrlForStore(m_Web.GetServerRelativeUrlFromUrl(m_strWebRelativeUrl, includeQueryString: false, canonicalizeUrl: false));
			Microsoft.SharePoint.WebPartPages.Utility.SplitUrl(fullOrRelativeUri, out var dirName, out var leafName);
			SqlParameter DocId;
			using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetDocIdUrl(m_Web.Site.ID, dirName, leafName, out DocId))
			{
				m_Web.Site.SqlSession.ExecuteNonQuery(sPSqlCommand);
				if (sPSqlCommand.ReturnValue == 0 && !(DocId.Value is DBNull))
				{
					m_uniqueId = (Guid)DocId.Value;
				}
			}
			if (m_uniqueId == Guid.Empty)
			{
				throw new FileNotFoundException();
			}
		}
	}

	internal SPListItem GetItem(string strFileRef, params string[] fields)
	{
		InitializeCorrespondingItems(fields);
		return (SPListItem)m_FileRefDict[strFileRef];
	}

	private IList<SPContentType> GetContentTypes(string ids)
	{
		if (ids == null || ids.Length == 0)
		{
			return null;
		}
		SPContentTypeCollection contentTypes = ParentList.ContentTypes;
		IList<SPContentType> list = new List<SPContentType>();
		string[] array = ids.Split(',');
		foreach (string id in array)
		{
			SPContentType sPContentType = contentTypes[new SPContentTypeId(id)];
			if (sPContentType != null && sPContentType.IsAllowedInContentTypeOrder)
			{
				list.Add(sPContentType);
			}
		}
		return list;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	string ISPShareableByLinkObject.ShareByLink(bool bReadWrite)
	{
		return SPShareByLinkImplementation.ShareByLink(this, bReadWrite, SPShareByLinkHelper.SharingType.Default);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	string ISPShareableByLinkObject.ShareByLink(bool bReadWrite, SPShareByLinkHelper.SharingType type)
	{
		return SPShareByLinkImplementation.ShareByLink(this, bReadWrite, type);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	string ISPShareableByLinkObject.ShareByLink(bool bReadWrite, DateTime? expiration)
	{
		return SPShareByLinkImplementation.ShareByLink(this, bReadWrite, SPShareByLinkHelper.SharingType.Default, expiration);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	string ISPShareableByLinkObject.ShareByLink(bool bReadWrite, SPShareByLinkHelper.SharingType type, DateTime? expiration)
	{
		return SPShareByLinkImplementation.ShareByLink(this, bReadWrite, type, expiration);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	void ISPShareableByLinkObject.UnshareLink(bool bReadWrite)
	{
		SPShareByLinkImplementation.UnshareLink(this, bReadWrite, SPShareByLinkHelper.SharingType.Default);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	void ISPShareableByLinkObject.UnshareLink(bool bReadWrite, SPShareByLinkHelper.SharingType type)
	{
		SPShareByLinkImplementation.UnshareLink(this, bReadWrite, type);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	string ISPShareableByLinkObject.GetSharingLink(bool bReadWrite)
	{
		return SPShareByLinkImplementation.GetSharingLink(this, bReadWrite, SPShareByLinkHelper.SharingType.Default);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	string ISPShareableByLinkObject.GetSharingLink(bool bReadWrite, SPShareByLinkHelper.SharingType type)
	{
		return SPShareByLinkImplementation.GetSharingLink(this, bReadWrite, type);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	string ISPShareableByLinkObject.GetSharingLink(bool bReadWrite, SPRoleAssignmentCollection roleAssignments)
	{
		return SPShareByLinkImplementation.GetSharingLink(this, bReadWrite, SPShareByLinkHelper.SharingType.Default, roleAssignments);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	string ISPShareableByLinkObject.GetSharingLink(bool bReadWrite, SPShareByLinkHelper.SharingType type, SPRoleAssignmentCollection roleAssignments)
	{
		return SPShareByLinkImplementation.GetSharingLink(this, bReadWrite, type, roleAssignments);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	bool ISPShareableByLinkObject.CanManageSharingLink(bool bReadWrite)
	{
		return SPShareByLinkImplementation.CanManageSharingLink(this, bReadWrite, SPShareByLinkHelper.SharingType.Default);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	bool ISPShareableByLinkObject.CanManageSharingLink(bool bReadWrite, SPShareByLinkHelper.SharingType type)
	{
		return SPShareByLinkImplementation.CanManageSharingLink(this, bReadWrite, type);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	bool ISPShareableByLinkObject.CanGetSharingLink(bool bReadWrite)
	{
		return SPShareByLinkImplementation.CanGetSharingLink(this, bReadWrite, SPShareByLinkHelper.SharingType.Default);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	bool ISPShareableByLinkObject.CanGetSharingLink(bool bReadWrite, SPShareByLinkHelper.SharingType type)
	{
		return SPShareByLinkImplementation.CanGetSharingLink(this, bReadWrite, type);
	}

	private void ThrowIfNullProperties()
	{
		if (Properties == null)
		{
			throw new FileNotFoundException(SPResource.GetString(CultureInfo.CurrentUICulture, "FileNotFound"));
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public string GetWOPILegacySupportUrl(SPWOPIFrameAction action)
	{
		return SPWOPIHost.GetWOPIRestrictedTargetUrl(this, action);
	}

	internal void OnRESTfulQuerying(RESTfulQuery query)
	{
		if (query != null && query.ShouldSelectProperty("StorageMetrics", excludeFromDefaultRetrieval: true))
		{
			m_Web.IncludeStorageMetrics = true;
		}
	}

	internal void OnQuerying(ClientQuery query, ClientQuery childItemQuery)
	{
		if (query != null && query.ContainsProperty("StorageMetrics"))
		{
			m_Web.IncludeStorageMetrics = true;
		}
	}
}
