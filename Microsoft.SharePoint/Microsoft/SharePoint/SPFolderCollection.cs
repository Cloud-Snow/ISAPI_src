using System;
using System.IO;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPFolder" /> objects.</summary>
[ClientCallableType(Name = "FolderCollection", ServerTypeId = "{b6b425aa-9e17-4205-a4aa-b82c2c3f884d}", CollectionIndexerMethodClientName = "GetByUrl", CollectionCreateEntityMethodClientName = "Create", CollectionChildItemType = typeof(SPFolder), SampleUrl = "{apiroot}/web/folders", OnQueryingMethodName = "OnQuerying", OnRESTfulQueryingMethodName = "OnRESTfulQuerying")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFolderCollection : SPBaseCollection
{
	private readonly SPWeb m_Web;

	private readonly SPFolder m_Folder;

	internal override bool IsDirty => !m_Folder.m_bFilesAndFoldersInited;

	/// <summary>Gets the parent Web site of the collection. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the parent site.</returns>
	public SPWeb Web => m_Web;

	/// <summary>Gets the parent folder of the collection. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFolder" /> object that represents the parent folder.</returns>
	public SPFolder Folder => m_Folder;

	/// <summary>Gets the number of folders in the collection. </summary>
	/// <returns>A 32-bit integer that represents the number of folders.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			m_Folder.EnsureFileFolderData();
			return m_Folder.m_NumberOfSubFolders;
		}
	}

	/// <summary>Gets the folder object at the specified index in the collection. In C#, this property is an indexer for the <see cref="T:Microsoft.SharePoint.SPFolderCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFolder" /> object that represents the folder.</returns>
	/// <param name="iIndex">A 32-bit integer that specifies the index of the folder.</param>
	public SPFolder this[int iIndex]
	{
		get
		{
			if (iIndex < 0 || iIndex >= Count)
			{
				throw new ArgumentOutOfRangeException();
			}
			return new SPFolder(this, iIndex);
		}
	}

	/// <summary>Gets the folder object that is located at the specified URL from the collection. In C#, this property is an indexer for the <see cref="T:Microsoft.SharePoint.SPFolderCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFolder" /> object that represents the folder.</returns>
	/// <param name="urlOfFolder">A string that contains the URL.</param>
	public SPFolder this[string urlOfFolder]
	{
		get
		{
			SPFolder folderByUrl = GetFolderByUrl(urlOfFolder);
			if (folderByUrl == null)
			{
				throw new ArgumentException();
			}
			return folderByUrl;
		}
	}

	internal SPFolderCollection(SPWeb web, SPFolder folder)
	{
		m_Web = web;
		m_Folder = folder;
	}

	internal void SetParentFolderAsDirty()
	{
		m_Folder.m_bFilesAndFoldersInited = false;
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
		m_Folder.EnsureFileFolderData();
	}

	[ClientCallableMethod(Name = "GetByUrl", CacheReturnValue = true, OperationType = OperationType.Read)]
	internal SPFolder GetByUrl_Client(string url)
	{
		if (string.IsNullOrEmpty(url))
		{
			throw SPUtility.GetStandardArgumentException("url");
		}
		SPFolder folderByUrl = GetFolderByUrl(url);
		if (folderByUrl == null)
		{
			ULS.SendTraceTag(2216092u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "The folder {0} does not exist.", url);
			throw new DirectoryNotFoundException();
		}
		return folderByUrl;
	}

	internal SPFolder GetFolderByUrl(string urlOfFolder)
	{
		string webRelativeUrl = m_Web.GetWebRelativeUrl(urlOfFolder, m_Folder, includeQueryString: true, canonicalizeUrl: true);
		for (int i = 0; i < Count; i++)
		{
			if (SPUtility.StsCompareStrings((string)m_Folder.m_SubFolders[0, i], webRelativeUrl))
			{
				return new SPFolder(this, i);
			}
		}
		return null;
	}

	/// <summary>Adds the folder that is located at the specified URL to the collection. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFolder" /> object that represents the folder.</returns>
	/// <param name="strUrl">A string that specifies the URL of the folder.</param>
	[ClientCallableMethod(ReturnObjectIdentity = true, AddReturnValueToCollection = true)]
	public SPFolder Add(string url)
	{
		string newETag;
		return AddInternalCore(url, 0, overwrite: true, Guid.Empty, out newETag);
	}

	[ClientCallableMethod(ReturnObjectIdentity = true, AddReturnValueToCollection = true)]
	public SPFolder AddWithOverwrite(string url, bool overwrite)
	{
		string newETag;
		return AddInternalCore(url, 0, overwrite, Guid.Empty, out newETag);
	}

	internal SPFolder Add(string url, bool overwrite, Guid originatorId, out string newETag)
	{
		return AddInternalCore(url, 0, overwrite, originatorId, out newETag);
	}

	[ClientCallableExceptionConstraint(FixedId = "1", Condition = "Value does not fall within the expected range.", ErrorType = typeof(ArgumentException))]
	[ClientCallableMethod(Name = "Create", ReturnObjectIdentity = true, AddReturnValueToCollection = true, ClientLibraryTargets = ClientLibraryTargets.IntrinsicRESTful)]
	internal SPFolder Create_Client(SPFolderEntityData parameters)
	{
		if (parameters == null)
		{
			throw new ArgumentNullException("parameters");
		}
		SPFolder sPFolder = AddInternal(parameters.ServerRelativeUrl, 0);
		if (sPFolder != null && RESTfulCreateOperationContext.Current != null)
		{
			RESTfulCreateOperationContext.Current.Update(sPFolder);
			sPFolder.Update();
		}
		return sPFolder;
	}

	internal SPFolder AddInternal(string strUrl, int userId)
	{
		string newETag;
		return AddInternalCore(strUrl, userId, overwrite: true, Guid.Empty, out newETag);
	}

	internal SPFolder AddInternalCore(string strUrl, int userId, bool overwrite, Guid originatorId, out string newETag)
	{
		string webRelativeUrl = m_Web.GetWebRelativeUrl(strUrl, m_Folder, includeQueryString: true, canonicalizeUrl: true);
		try
		{
			SPUtility.RecordFolderCreated();
			m_Web.Request.AddUrl(m_Web.Url, webRelativeUrl, overwrite, userId, ref originatorId, out newETag);
		}
		finally
		{
			SetParentFolderAsDirty();
		}
		return m_Web.GetFolder(webRelativeUrl);
	}

	/// <summary>Deletes the folder that is located at the specified URL from the collection. </summary>
	/// <param name="strUrl">A string that specifies the URL.</param>
	public void Delete(string strUrl)
	{
		this[strUrl].Delete();
	}

	internal SPListItem GetItem(string strFolderRef)
	{
		return m_Folder.GetItem(strFolderRef);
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
		if (childItemQuery != null && childItemQuery.ContainsProperty("StorageMetrics"))
		{
			m_Web.IncludeStorageMetrics = true;
		}
	}
}
