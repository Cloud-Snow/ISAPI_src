using System;
using System.Collections;
using System.IO;
using System.Security.Permissions;
using Cobalt;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.CoordinatedStreamBuffer;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Win32;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPFile" /> objects.</summary>
[ClientCallableType(Name = "FileCollection", ServerTypeId = "{d367b17c-170b-4691-a1e3-8bccf7686ce4}", CollectionIndexerMethodClientName = "GetByUrl", CollectionChildItemType = typeof(SPFile), SampleUrl = "{apiroot}/web/folders/getbyurl({folderrelativeurl})/files")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFileCollection : SPBaseCollection
{
	private readonly SPWeb m_Web;

	private readonly SPFolder m_Folder;

	internal override bool IsDirty => !m_Folder.m_bFilesAndFoldersInited;

	/// <summary>Gets the site to which the collection belongs. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the Web site.</returns>
	public SPWeb Web => m_Web;

	/// <summary>Gets the parent folder of the collection. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFolder" /> object that represents the parent folder.</returns>
	public SPFolder Folder => m_Folder;

	/// <summary>Gets the number of files in the collection. </summary>
	/// <returns>A 32-bit integer that represents the number of files.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			m_Folder.EnsureFileFolderData();
			return m_Folder.m_NumberOfFiles;
		}
	}

	internal bool InDocumentLibrary => Guid.Empty != DocumentLibraryId;

	internal Guid DocumentLibraryId => m_Folder.ContainingDocumentLibrary;

	/// <summary>Gets the file object at the specified index in the collection. In Microsoft Visual C#, this property is an indexer for the <see cref="T:Microsoft.SharePoint.SPFileCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="iIndex">A 32-bit integer that specifies the index of the file.</param>
	public SPFile this[int iIndex]
	{
		get
		{
			if (iIndex < 0 || iIndex >= Count)
			{
				throw new ArgumentOutOfRangeException("iIndex");
			}
			return new SPFile(this, iIndex);
		}
	}

	/// <summary>Gets the file object with the specified URL from the collection. In Microsoft Visual C#, this property is an indexer for the <see cref="T:Microsoft.SharePoint.SPFileCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="urlOfFile">A string that contains the URL of the file.</param>
	public SPFile this[string urlOfFile]
	{
		get
		{
			if (string.IsNullOrEmpty(urlOfFile))
			{
				throw SPUtility.GetStandardArgumentException("urlOfFile");
			}
			SPFile fileByUrlNoThrow = GetFileByUrlNoThrow(urlOfFile);
			if (fileByUrlNoThrow != null)
			{
				return fileByUrlNoThrow;
			}
			throw SPUtility.GetStandardArgumentException("urlOfFile");
		}
	}

	internal SPFileCollection(SPWeb web, SPFolder folder)
	{
		m_Web = web;
		m_Folder = folder;
	}

	internal SPListItem GetItem(string strFileRef)
	{
		return m_Folder.GetItem(strFileRef);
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

	[ClientCallableMethod(CacheReturnValue = true, OperationType = OperationType.Read)]
	internal SPFile GetByUrl(string url)
	{
		if (string.IsNullOrEmpty(url))
		{
			throw SPUtility.GetStandardArgumentException("url");
		}
		SPFile fileByUrlNoThrow = GetFileByUrlNoThrow(url);
		if (fileByUrlNoThrow != null)
		{
			return fileByUrlNoThrow;
		}
		ULS.SendTraceTag(2216091u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "The file {0} does not exist.", url);
		throw new FileNotFoundException();
	}

	internal SPFile GetFileByUrlNoThrow(string urlOfFile)
	{
		string webRelativeUrl = Web.GetWebRelativeUrl(urlOfFile, m_Folder, includeQueryString: true, canonicalizeUrl: true);
		for (int i = 0; i < Count; i++)
		{
			if (SPUtility.StsCompareStrings((string)m_Folder.m_Files[0, i], webRelativeUrl))
			{
				return new SPFile(this, i);
			}
		}
		return null;
	}

	[ClientCallableMethod(Name = "GetByUrlOrAddStub", ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	internal SPFile GetByUrlOrAddStub(string urlOfFile)
	{
		if (string.IsNullOrEmpty(urlOfFile))
		{
			throw SPUtility.GetStandardArgumentException("urlOfFile");
		}
		return GetByUrlOrAddStub(urlOfFile, createMode: false);
	}

	[ClientCallableMethod(Name = "AddStub", ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	internal SPFile AddStub(string urlOfFile)
	{
		if (string.IsNullOrEmpty(urlOfFile))
		{
			throw SPUtility.GetStandardArgumentException("urlOfFile");
		}
		return GetByUrlOrAddStub(urlOfFile, createMode: true);
	}

	private SPFile GetByUrlOrAddStub(string urlOfFile, bool createMode)
	{
		SPFile sPFile = null;
		try
		{
			Stream file = Stream.Null;
			Hashtable hashtable = new Hashtable();
			hashtable.Add("vti_bitsstubfile", true);
			object o = null;
			SPUtility.UpdateArrayFromHashtable(ref o, hashtable);
			SPFileCollectionAddParameters sPFileCollectionAddParameters = new SPFileCollectionAddParameters();
			sPFileCollectionAddParameters.AutoCheckoutOnInvalidData = true;
			sPFileCollectionAddParameters.CheckRequiredFields = true;
			sPFileCollectionAddParameters.Overwrite = false;
			sPFileCollectionAddParameters.Properties = o;
			SPFileCollectionAddParameters parameters = sPFileCollectionAddParameters;
			sPFile = Add(urlOfFile, file, parameters);
		}
		catch (SPException ex)
		{
			bool flag = true;
			if (ex.ErrorCode == -2130575257)
			{
				sPFile = GetByUrl(urlOfFile);
				if (createMode)
				{
					bool flag2 = false;
					object property = sPFile.GetProperty("vti_bitsstubfile");
					if (property != null)
					{
						flag2 = (bool)property;
					}
					if (flag2)
					{
						flag = false;
					}
				}
				else
				{
					flag = false;
				}
			}
			if (flag)
			{
				throw;
			}
		}
		return sPFile;
	}

	[ClientCallableExceptionConstraint(FixedId = "6", ErrorType = typeof(SPFileLockException), ErrorCode = -2147018887, Condition = "There is an exclusive lock on the Temp file")]
	[ClientCallableExceptionConstraint(FixedId = "7", ErrorType = typeof(SPFileLockException), ErrorCode = -2147018894, Condition = "There is a shared lock on the Temp file")]
	[ClientCallableExceptionConstraint(FixedId = "9", ErrorType = typeof(SPFileLockException), ErrorCode = -2147024729, Condition = "Temp file is not locked")]
	[ClientCallableMethod(Name = "Add", ReturnObjectIdentity = true, AddReturnValueToCollection = true, ResourceUsageHints = ResourceUsageHints.LongOperation, ClientMethodEndCodeSnippet = "ret.InitFromCreationInformation({0});")]
	internal SPFile Add([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull, Value = "parameters must not be null")][ClientCallableParameter(RESTfulParameterSource = RESTfulParameterSource.Path)] SPFileCreationInformation parameters)
	{
		if (parameters == null)
		{
			throw SPUtility.GetStandardArgumentNullException("parameters");
		}
		if (parameters.Url == null)
		{
			throw SPUtility.GetStandardArgumentNullException("parameters.Url");
		}
		if (parameters.Url.Trim().Length == 0)
		{
			throw SPUtility.GetStandardArgumentException("parameters.Url");
		}
		if (parameters.Content == null && parameters.ContentStream == null)
		{
			throw SPUtility.GetStandardArgumentException("parameters.Content, parameters.ContentStream");
		}
		string url = parameters.Url;
		if (parameters.ContentStream != null)
		{
			return Add(url, parameters.ContentStream, parameters.Overwrite);
		}
		byte[] content = parameters.Content;
		return Add(url, content, parameters.Overwrite);
	}

	/// <summary>Creates a file in the collection based on the specified URL and on a byte array that contains the file. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="urlOfFile">A string that specifies the URL for the file.</param>
	/// <param name="file">A byte array containing the file.</param>
	public SPFile Add(string urlOfFile, byte[] file)
	{
		return Add(urlOfFile, file, overwrite: false, string.Empty, checkRequiredFields: false);
	}

	/// <summary>Creates a file in the collection based on the specified URL, a byte array that contains a file, and a hash table that contains metadata for the file.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="urlOfFile">A string that specifies the URL for the file.</param>
	/// <param name="file">A byte array containing the file.</param>
	/// <param name="properties">A System.Collections.Hashtable object containing metadata for the file.</param>
	public SPFile Add(string urlOfFile, byte[] file, Hashtable properties)
	{
		return Add(urlOfFile, file, properties, overwrite: false);
	}

	/// <summary>Creates a file in the collection based on the specified URL, a Stream object that contains a file, and a hash table that contains metadata for the file.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="urlOfFile">A string that specifies the URL for the file.</param>
	/// <param name="file"></param>
	/// <param name="properties">A System.Collections.Hashtable object containing metadata for the file.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public SPFile Add(string urlOfFile, Stream file, Hashtable properties)
	{
		return Add(urlOfFile, file, properties, overwrite: false);
	}

	/// <summary>Creates a file in the collection based on the specified URL and on a byte array that contains a file, overwriting any file of the same name only if <paramref name="overwrite" /> is true.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="urlOfFile">A string that specifies the URL for the file.</param>
	/// <param name="file">A byte array containing the file.</param>
	/// <param name="overwrite">true to overwrite a file of the same name; otherwise, false.</param>
	public SPFile Add(string urlOfFile, byte[] file, bool overwrite)
	{
		return Add(urlOfFile, file, overwrite, string.Empty, checkRequiredFields: false);
	}

	/// <summary>Creates a file in the collection based on the specified URL and on a Stream object that contains a file.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="urlOfFile">A string that specifies the URL for the file.</param>
	/// <param name="file"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public SPFile Add(string urlOfFile, Stream file)
	{
		return Add(urlOfFile, file, overwrite: false, string.Empty, checkRequiredFields: false);
	}

	/// <summary>Creates a file in the collection based on the specified URL and on a Stream object that contains a file, overwriting any file of the same name only if <paramref name="overwrite" /> is true.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="urlOfFile">A string that specifies the URL for the file.</param>
	/// <param name="file"></param>
	/// <param name="overwrite">true to overwrite a file of the same name; otherwise, false.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public SPFile Add(string urlOfFile, Stream file, bool overwrite)
	{
		return Add(urlOfFile, file, overwrite, string.Empty, checkRequiredFields: false);
	}

	/// <summary>Creates a file in the collection based on the specified URL, a Stream object that contains a file, and a hash table that contains metadata for the file, overwriting any file of the same name only if <paramref name="overwrite" /> is true.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="urlOfFile">A string that specifies the URL for the file.</param>
	/// <param name="file"></param>
	/// <param name="properties">A System.Collections.Hashtable object containing metadata for the file.</param>
	/// <param name="overwrite">true to overwrite a file of the same name; otherwise, false.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public SPFile Add(string urlOfFile, Stream file, Hashtable properties, bool overwrite)
	{
		return Add(urlOfFile, file, properties, overwrite, requireWebFilePermissions: true);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPFile Add(string urlOfFile, Stream file, Hashtable properties, bool overwrite, bool requireWebFilePermissions)
	{
		object o = null;
		long num = 1024L;
		if (overwrite)
		{
			num |= 1;
		}
		if (!requireWebFilePermissions)
		{
			num |= int.MinValue;
		}
		SPUtility.UpdateArrayFromHashtable(ref o, properties);
		SPVirusCheckStatus virusCheckStatus;
		string virusCheckMessage;
		string etagNew;
		bool ignoredRequiredProps;
		SPFileInfo fileProps;
		SPFile result = AddStreamOrBytesInternal(urlOfFile, file, -1L, null, num, null, null, 0, 0, DateTime.MinValue, DateTime.MinValue, o, string.Empty, null, null, null, SPFile.SPLockType.None, null, TimeSpan.Zero, validateRequiredFields: false, Guid.Empty, Guid.Empty, out virusCheckStatus, out virusCheckMessage, out etagNew, out ignoredRequiredProps, out fileProps);
		if (virusCheckStatus != SPVirusCheckStatus.Clean && virusCheckStatus != SPVirusCheckStatus.Cleaned)
		{
			throw new SPException(virusCheckMessage);
		}
		return result;
	}

	/// <summary>Creates a file in the collection based on the specified URL, byte array that contains a file, check-in comment, and Boolean value specifying whether to check required fields, overwriting any file of the same name only if <paramref name="overwrite" /> is true.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="urlOfFile">A string that specifies the URL for the file.</param>
	/// <param name="file">A byte array containing the file.</param>
	/// <param name="overwrite">true to overwrite a file of the same name; otherwise, false.</param>
	/// <param name="checkInComment">A string containing a check-in comment to use when creating the file in the collection.  </param>
	/// <param name="checkRequiredFields">true to check required fields when saving the file; otherwise, false.  </param>
	public SPFile Add(string urlOfFile, byte[] file, bool overwrite, string checkInComment, bool checkRequiredFields)
	{
		long num = 0L;
		if (overwrite)
		{
			num |= 1;
		}
		if (checkRequiredFields)
		{
			num |= 0x200000;
		}
		SPFile result;
		SPVirusCheckStatus virusCheckStatus;
		string virusCheckMessage;
		using (Stream file2 = new MemoryStream(file))
		{
			result = AddStreamOrBytesInternal(urlOfFile, file2, -1L, null, num, null, null, 0, 0, DateTime.MinValue, DateTime.MinValue, null, checkInComment, null, null, null, SPFile.SPLockType.None, null, TimeSpan.Zero, validateRequiredFields: false, Guid.Empty, Guid.Empty, out virusCheckStatus, out virusCheckMessage, out var _, out var _, out var _);
		}
		if (virusCheckStatus != SPVirusCheckStatus.Clean && virusCheckStatus != SPVirusCheckStatus.Cleaned)
		{
			throw new SPException(virusCheckMessage);
		}
		return result;
	}

	public SPFile Add(string urlOfFile, byte[] file, SPFileCollectionAddParameters parameters)
	{
		bool ignoredRequiredProps = false;
		if (parameters == null)
		{
			throw SPUtility.GetStandardArgumentNullException("parameters");
		}
		long num = 0L;
		if (parameters.Overwrite)
		{
			num |= 1;
		}
		if (parameters.CheckRequiredFields)
		{
			num |= 0x200000;
		}
		if (parameters.AutoCheckoutOnInvalidData)
		{
			num |= 0x10000000;
		}
		if (!parameters.RequireWebFilePermissions)
		{
			num |= int.MinValue;
		}
		if (parameters.FailIfRequiredCheckout)
		{
			num |= 4;
		}
		if (parameters.SyncUpdate)
		{
			num |= 0x20000000;
		}
		if (parameters.RecalculateHash && !SPFarm.CheckFlag(ServerDebugFlags.DisableRecalculateHash))
		{
			num |= 0x1000000000L;
		}
		if (parameters.LastModifiedTime != DateTime.MinValue)
		{
			num |= 0x20;
		}
		if (parameters.PersistBITSStreamInfo)
		{
			num |= 0x2000000000L;
		}
		SPFile result;
		SPVirusCheckStatus virusCheckStatus;
		string virusCheckMessage;
		string etagNew;
		SPFileInfo fileProps;
		using (Stream file2 = new MemoryStream(file))
		{
			result = AddStreamOrBytesInternal(urlOfFile, file2, -1L, null, num, null, null, 0, 0, DateTime.MinValue, parameters.LastModifiedTime, parameters.Properties, parameters.CheckInComment, parameters.FileFormatMetaInfo, null, null, parameters.LockType, parameters.LockId, parameters.LockTimeout, parameters.ValidateRequiredFields, parameters.BITSSessionId, parameters.OriginatorId, out virusCheckStatus, out virusCheckMessage, out etagNew, out ignoredRequiredProps, out fileProps);
		}
		parameters.OutVirusCheckStatus = virusCheckStatus;
		parameters.OutVirusCheckMessage = virusCheckMessage;
		parameters.OutETag = etagNew;
		parameters.OutIgnoredRequiredProperties = ignoredRequiredProps;
		parameters.OutBITSStreamInfo = (string.IsNullOrEmpty(fileProps.strBITSInfo) ? null : SPFileBITSStreamInfo.FromString(fileProps.strBITSInfo));
		if (parameters.ThrowOnVirusFound && virusCheckStatus != SPVirusCheckStatus.Clean && virusCheckStatus != SPVirusCheckStatus.Cleaned)
		{
			throw new SPException(virusCheckMessage);
		}
		return result;
	}

	/// <summary>Creates a file in the collection based on the specified URL, on a byte array that contains a file, on user objects that represent the users who created and last modified the file, and on DateTime values that specify when they did so.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="urlOfFile">A string that specifies the URL for the file.</param>
	/// <param name="file">A byte array containing the file.</param>
	/// <param name="createdBy">An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user who created the file.</param>
	/// <param name="modifiedBy">An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user who last modified the file.</param>
	/// <param name="timeCreated">A System.DateTime value that specifies when the file was created. To set the time created, you must also set this value through the indexer of the list item that is associated with the file and call the <see cref="M:Microsoft.SharePoint.SPListItem.Update" /> method.</param>
	/// <param name="timeLastModified">A System.DateTime value that specifies when the file was last modified. To set the time last modified, you must also set this value through the indexer of the list item that is associated with the file and call the <see cref="M:Microsoft.SharePoint.SPListItem.Update" /> method.</param>
	public SPFile Add(string urlOfFile, byte[] file, SPUser createdBy, SPUser modifiedBy, DateTime timeCreated, DateTime timeLastModified)
	{
		return Add(urlOfFile, file, null, createdBy, modifiedBy, timeCreated, timeLastModified, overwrite: true);
	}

	public SPFile Add(string urlOfFile, byte[] file, Hashtable properties, SPUser createdBy, SPUser modifiedBy, DateTime timeCreated, DateTime timeLastModified, bool overwrite)
	{
		if (createdBy == null || modifiedBy == null)
		{
			throw SPUtility.GetStandardArgumentException("createdBy, modifiedBy");
		}
		ValidateUser(createdBy);
		ValidateUser(modifiedBy);
		_ = Web.Url;
		long num = 8L;
		if (overwrite)
		{
			num |= 1;
		}
		object o = null;
		SPUtility.UpdateArrayFromHashtable(ref o, properties);
		SPFile result;
		SPVirusCheckStatus virusCheckStatus;
		string virusCheckMessage;
		using (Stream file2 = new MemoryStream(file))
		{
			result = AddStreamOrBytesInternal(urlOfFile, file2, -1L, null, num, createdBy.LoginName, modifiedBy.LoginName, createdBy.ID, modifiedBy.ID, timeCreated, timeLastModified, o, string.Empty, null, null, null, SPFile.SPLockType.None, null, TimeSpan.Zero, validateRequiredFields: false, Guid.Empty, Guid.Empty, out virusCheckStatus, out virusCheckMessage, out var _, out var _, out var _);
		}
		if (virusCheckStatus != SPVirusCheckStatus.Clean && virusCheckStatus != SPVirusCheckStatus.Cleaned)
		{
			throw new SPException(virusCheckMessage);
		}
		return result;
	}

	/// <summary>Creates a file in the collection based on the specified URL, on a Stream object that contains a file, on user objects that represent the users who created and last modified the file, and on DateTime values that specify when they did so.  </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="urlOfFile">A string that specifies the URL for the file.</param>
	/// <param name="file"></param>
	/// <param name="createdBy">An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user who created the file.</param>
	/// <param name="modifiedBy">An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user who last modified the file.</param>
	/// <param name="timeCreated">A System.DateTime value that specifies when the file was created. To set the time created, you must also set this value through the indexer of the list item that is associated with the file and call the <see cref="M:Microsoft.SharePoint.SPListItem.Update" /> method.</param>
	/// <param name="timeLastModified">A System.DateTime value that specifies when the file was last modified. To set the time last modified, you must also set this value through the indexer of the list item that is associated with the file and call the <see cref="M:Microsoft.SharePoint.SPListItem.Update" /> method.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public SPFile Add(string urlOfFile, Stream file, SPUser createdBy, SPUser modifiedBy, DateTime timeCreated, DateTime timeLastModified)
	{
		return Add(urlOfFile, file, null, createdBy, modifiedBy, timeCreated, timeLastModified, string.Empty, overwrite: true);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public SPFile Add(string urlOfFile, Stream file, Hashtable properties, SPUser createdBy, SPUser modifiedBy, DateTime timeCreated, DateTime timeLastModified, string checkInComment, bool overwrite)
	{
		return Add(urlOfFile, file, properties, createdBy, modifiedBy, timeCreated, timeLastModified, checkInComment, overwrite, requireWebFilePermissions: true);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPFile Add(string urlOfFile, Stream file, Hashtable properties, SPUser createdBy, SPUser modifiedBy, DateTime timeCreated, DateTime timeLastModified, string checkInComment, bool overwrite, bool requireWebFilePermissions)
	{
		if (createdBy == null || modifiedBy == null)
		{
			throw SPUtility.GetStandardArgumentException("createdBy, modifiedBy");
		}
		object o = null;
		long num = 1024L;
		if (overwrite)
		{
			num |= 1;
		}
		if (!requireWebFilePermissions)
		{
			num |= int.MinValue;
		}
		SPUtility.UpdateArrayFromHashtable(ref o, properties);
		SPVirusCheckStatus virusCheckStatus;
		string virusCheckMessage;
		string etagNew;
		SPFile result = AddStreamInternal(urlOfFile, file, null, bIsMigrate: true, bIsPublish: false, bcheckRequiredProps: false, bAutoCheckoutOnInvalidData: false, bForceCreateVersion: false, null, createdBy, modifiedBy, timeCreated, timeLastModified, o, checkInComment, overwrite, null, null, bSyncUpdate: false, out virusCheckStatus, out virusCheckMessage, out etagNew);
		if (virusCheckStatus != SPVirusCheckStatus.Clean && virusCheckStatus != SPVirusCheckStatus.Cleaned)
		{
			throw new SPException(virusCheckMessage);
		}
		return result;
	}

	/// <summary>Creates a file in the collection based on the specified URL and template file type. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="urlOfFile">A string that specifies the URL for the file.</param>
	/// <param name="templateFileType">An <see cref="T:Microsoft.SharePoint.SPTemplateFileType" /> value that specifies whether the page is a standard SharePoint page or a wiki page.</param>
	[ClientCallableMethod(Name = "AddTemplateFile", ReturnObjectIdentity = true, AddReturnValueToCollection = true)]
	public SPFile Add([ClientCallableConstraint(FixedId = "a", Type = ClientCallableConstraintType.NotNull, Value = "The urlOfFile must not be null")][ClientCallableConstraint(FixedId = "b", Type = ClientCallableConstraintType.NotEmpty, Value = "The urlOfFile must not be empty")] string urlOfFile, [ClientCallableConstraint(FixedId = "c", Type = ClientCallableConstraintType.ConditionalExpressionTrue, Expression = "{1} == TemplateFileType.StandardPage || {1} == TemplateFileType.WikiPage || {1} == TemplateFileType.FormPage", Value = "The templateFileType must be Standard or Wiki or Form")] SPTemplateFileType templateFileType)
	{
		string sourceFilePath = null;
		if (string.IsNullOrEmpty(urlOfFile))
		{
			SPUtility.ThrowArgumentExceptionWithTraceTag(859204468u, ULSCat.msoulscat_WSS_Files, "urlOfFile", typeof(ArgumentNullException));
		}
		switch (templateFileType)
		{
		case SPTemplateFileType.StandardPage:
			sourceFilePath = "pages\\viewpage.aspx";
			break;
		case SPTemplateFileType.WikiPage:
			sourceFilePath = "DocumentTemplates\\wkpstd.aspx";
			break;
		case SPTemplateFileType.FormPage:
			sourceFilePath = "pages\\form.aspx";
			break;
		default:
			SPUtility.ThrowArgumentExceptionWithTraceTag(859204471u, ULSCat.msoulscat_WSS_Files, "templateFileType", typeof(ArgumentException));
			break;
		}
		return AddGhosted(sourceFilePath, urlOfFile, bIsPublishing: false);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public SPFile Add(string urlOfFile, Stream file, SPFileCollectionAddParameters parameters)
	{
		if (parameters == null)
		{
			throw SPUtility.GetStandardArgumentNullException("parameters");
		}
		long num = 0L;
		if (parameters.Overwrite)
		{
			num |= 1;
		}
		if (parameters.CheckRequiredFields)
		{
			num |= 0x200000;
		}
		if (parameters.AutoCheckoutOnInvalidData)
		{
			num |= 0x10000000;
		}
		if (parameters.CreateParentFolder)
		{
			num |= 2;
		}
		if (!parameters.RequireWebFilePermissions)
		{
			num |= int.MinValue;
		}
		if (parameters.FailIfRequiredCheckout)
		{
			num |= 4;
		}
		if (parameters.SyncUpdate)
		{
			num |= 0x20000000;
		}
		if (parameters.RecalculateHash && !SPFarm.CheckFlag(ServerDebugFlags.DisableRecalculateHash))
		{
			num |= 0x1000000000L;
		}
		if (parameters.LastModifiedTime != DateTime.MinValue)
		{
			num |= 0x20;
		}
		if (parameters.PersistBITSStreamInfo)
		{
			num |= 0x2000000000L;
		}
		SPVirusCheckStatus virusCheckStatus;
		string virusCheckMessage;
		string etagNew;
		bool ignoredRequiredProps;
		SPFileInfo fileProps;
		SPFile result = AddStreamOrBytesInternal(urlOfFile, file, parameters.FileSizeToSave, parameters.FileStreamManager, num, null, null, 0, 0, DateTime.MinValue, parameters.LastModifiedTime, parameters.Properties, parameters.CheckInComment, parameters.FileFormatMetaInfo, null, null, parameters.LockType, parameters.LockId, parameters.LockTimeout, parameters.ValidateRequiredFields, parameters.BITSSessionId, parameters.OriginatorId, out virusCheckStatus, out virusCheckMessage, out etagNew, out ignoredRequiredProps, out fileProps);
		parameters.OutVirusCheckStatus = virusCheckStatus;
		parameters.OutVirusCheckMessage = virusCheckMessage;
		parameters.OutETag = etagNew;
		parameters.OutIgnoredRequiredProperties = ignoredRequiredProps;
		parameters.OutBITSStreamInfo = (string.IsNullOrEmpty(fileProps.strBITSInfo) ? null : SPFileBITSStreamInfo.FromString(fileProps.strBITSInfo));
		if (parameters.ThrowOnVirusFound && virusCheckStatus != SPVirusCheckStatus.Clean && virusCheckStatus != SPVirusCheckStatus.Cleaned)
		{
			throw new SPException(virusCheckMessage);
		}
		return result;
	}

	/// <summary>Creates a file in the collection based on the specified URL, Stream object that contains a file, check-in comment, and Boolean value specifying whether to check required fields, overwriting any file of the same name only if <paramref name="overwrite" /> is true.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="urlOfFile">A string that specifies the URL for the file.</param>
	/// <param name="file"></param>
	/// <param name="overwrite">true to overwrite a file of the same name; otherwise, false.</param>
	/// <param name="checkInComment">A string containing a check-in comment to use when creating the file in the collection.  </param>
	/// <param name="checkRequiredFields">true to check required fields when saving the file; otherwise, false.  </param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public SPFile Add(string urlOfFile, Stream file, bool overwrite, string checkInComment, bool checkRequiredFields)
	{
		long num = 0L;
		if (overwrite)
		{
			num |= 1;
		}
		if (checkRequiredFields)
		{
			num |= 0x200000;
		}
		SPVirusCheckStatus virusCheckStatus;
		string virusCheckMessage;
		string etagNew;
		bool ignoredRequiredProps;
		SPFileInfo fileProps;
		SPFile result = AddStreamOrBytesInternal(urlOfFile, file, -1L, null, num, null, null, 0, 0, DateTime.MinValue, DateTime.MinValue, null, checkInComment, null, null, null, SPFile.SPLockType.None, null, TimeSpan.Zero, validateRequiredFields: false, Guid.Empty, Guid.Empty, out virusCheckStatus, out virusCheckMessage, out etagNew, out ignoredRequiredProps, out fileProps);
		if (virusCheckStatus != SPVirusCheckStatus.Clean && virusCheckStatus != SPVirusCheckStatus.Cleaned)
		{
			throw new SPException(virusCheckMessage);
		}
		return result;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public SPFile Add(string urlOfFile, Stream file, bool overwrite, bool checkRequiredFields, Stream fileFormatMetaInfo, out string etagNew)
	{
		long num = 0L;
		if (overwrite)
		{
			num |= 1;
		}
		if (checkRequiredFields)
		{
			num |= 0x200000;
		}
		SPVirusCheckStatus virusCheckStatus;
		string virusCheckMessage;
		bool ignoredRequiredProps;
		SPFileInfo fileProps;
		SPFile result = AddStreamOrBytesInternal(urlOfFile, file, -1L, null, num, null, null, 0, 0, DateTime.MinValue, DateTime.MinValue, null, null, fileFormatMetaInfo, null, null, SPFile.SPLockType.None, null, TimeSpan.Zero, validateRequiredFields: false, Guid.Empty, Guid.Empty, out virusCheckStatus, out virusCheckMessage, out etagNew, out ignoredRequiredProps, out fileProps);
		if (virusCheckStatus != SPVirusCheckStatus.Clean && virusCheckStatus != SPVirusCheckStatus.Cleaned)
		{
			throw new SPException(virusCheckMessage);
		}
		return result;
	}

	/// <summary>Creates a file in the collection based on the specified URL, a byte array that contains a file, and a hash table that contains metadata for the file, overwriting any file of the same name only if <paramref name="overwrite" /> is true.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the file.</returns>
	/// <param name="urlOfFile">A string that specifies the URL for the file.</param>
	/// <param name="file">A byte array containing the file.</param>
	/// <param name="properties">A System.Collections.Hashtable object containing metadata for the file.</param>
	/// <param name="overwrite">true to overwrite a file of the same name; otherwise, false.</param>
	public SPFile Add(string urlOfFile, byte[] file, Hashtable properties, bool overwrite)
	{
		object o = null;
		long num = 1024L;
		if (overwrite)
		{
			num |= 1;
		}
		SPUtility.UpdateArrayFromHashtable(ref o, properties);
		SPFile result;
		SPVirusCheckStatus virusCheckStatus;
		string virusCheckMessage;
		using (Stream file2 = new MemoryStream(file))
		{
			result = AddStreamOrBytesInternal(urlOfFile, file2, -1L, null, num, null, null, 0, 0, DateTime.MinValue, DateTime.MinValue, o, string.Empty, null, null, null, SPFile.SPLockType.None, null, TimeSpan.Zero, validateRequiredFields: false, Guid.Empty, Guid.Empty, out virusCheckStatus, out virusCheckMessage, out var _, out var _, out var _);
		}
		if (virusCheckStatus != SPVirusCheckStatus.Clean && virusCheckStatus != SPVirusCheckStatus.Cleaned)
		{
			throw new SPException(virusCheckMessage);
		}
		return result;
	}

	internal SPFile AddStreamInternal(string urlOfFile, Stream stream, SPFileStreamManager spfmgr, bool bIsMigrate, bool bIsPublish, bool bcheckRequiredProps, bool bAutoCheckoutOnInvalidData, bool bForceCreateVersion, string lockIdMatch, SPUser createdBy, SPUser modifiedBy, DateTime timeCreated, DateTime timeLastModified, object varProperties, string checkinComment, bool bOverwrite, Stream formatMetadata, string etagToMatch, bool bSyncUpdate, out SPVirusCheckStatus virusCheckStatus, out string virusCheckMessage, out string etagNew)
	{
		_ = Web.Url;
		long num = 0L;
		if (bOverwrite)
		{
			num |= 1;
		}
		if (bIsMigrate)
		{
			num |= 8;
			if (bIsPublish)
			{
				num |= 0x10;
			}
		}
		else
		{
			if (bcheckRequiredProps)
			{
				num |= 0x200000;
			}
			if (bAutoCheckoutOnInvalidData)
			{
				num |= 0x10000000;
			}
		}
		if (bForceCreateVersion)
		{
			num |= 0x1000;
		}
		if (bSyncUpdate)
		{
			num |= 0x20000000;
		}
		ValidateUser(createdBy);
		ValidateUser(modifiedBy);
		string createdBy2 = null;
		int createdByID = 0;
		if (createdBy != null)
		{
			createdBy2 = createdBy.LoginName;
			createdByID = createdBy.ID;
		}
		string modifiedBy2 = null;
		int modifiedByID = 0;
		if (modifiedBy != null)
		{
			modifiedBy2 = modifiedBy.LoginName;
			modifiedByID = modifiedBy.ID;
		}
		bool ignoredRequiredProps;
		SPFileInfo fileProps;
		return AddStreamOrBytesInternal(urlOfFile, stream, -1L, spfmgr, num, createdBy2, modifiedBy2, createdByID, modifiedByID, timeCreated, timeLastModified, varProperties, checkinComment, formatMetadata, lockIdMatch, etagToMatch, SPFile.SPLockType.None, null, TimeSpan.Zero, validateRequiredFields: false, Guid.Empty, Guid.Empty, out virusCheckStatus, out virusCheckMessage, out etagNew, out ignoredRequiredProps, out fileProps);
	}

	private SPFile AddStreamOrBytesInternal(string urlOfFile, Stream file, long fileSizeToSave, SPFileStreamManager spmgr, long fileOpt, string createdBy, string modifiedBy, int createdByID, int modifiedByID, DateTime timeCreated, DateTime timeLastModified, object varProperties, string checkInComment, Stream formatMetadata, string lockIdMatch, string etagToMatch, SPFile.SPLockType lockType, string lockId, TimeSpan lockTimeout, bool validateRequiredFields, Guid bitsSessionId, Guid originatorId, out SPVirusCheckStatus virusCheckStatus, out string virusCheckMessage, out string etagNew, out bool ignoredRequiredProps, out SPFileInfo fileProps)
	{
		string webRelativeUrl = Web.GetWebRelativeUrl(urlOfFile, m_Folder, includeQueryString: true, canonicalizeUrl: true);
		SPFileStream outStream = null;
		SPFileStream sPFileStream = null;
		ignoredRequiredProps = false;
		if (file == null && spmgr == null)
		{
			throw SPUtility.GetStandardArgumentNullException("file");
		}
		if (checkInComment == null)
		{
			checkInComment = string.Empty;
		}
		bool flag = false;
		byte piLevel;
		try
		{
			Microsoft.SharePoint.CoordinatedStreamBuffer.ILockBytes lockBytes = null;
			long num = -1L;
			if (file != null)
			{
				flag = SPFile.CloneStreamIfNeeded(Web, file, fileSizeToSave, out outStream);
				if (flag)
				{
					lockBytes = outStream.LockBytes;
					num = outStream.Length;
				}
				else
				{
					Bytes bytes = new BytesFromStream(file);
					lockBytes = new LockBytesFromBytes(bytes);
					num = bytes.Length;
				}
			}
			bool flag2 = formatMetadata == null;
			sPFileStream = ((!flag2) ? SPFile.CloneUnknownStreamToSPFileStream(Web, formatMetadata) : null);
			SPFileSaveParams sfsp = new SPFileSaveParams
			{
				PutFileOpt = fileOpt,
				bstrCreatedBy = createdBy,
				bstrModifiedBy = modifiedBy,
				iCreatedByID = createdByID,
				iModifiedByID = modifiedByID,
				varTimeCreated = (ulong)timeCreated.Ticks,
				varTimeLastModified = (ulong)timeLastModified.Ticks,
				varProperties = varProperties,
				bstrCheckinComment = checkInComment,
				bstrLockIdMatch = lockIdMatch,
				bstrEtagToMatch = etagToMatch,
				lockType = (int)lockType,
				lockId = lockId,
				minutes = (int)lockTimeout.TotalMinutes,
				fRefreshLock = 0,
				bValidateReqFields = (validateRequiredFields ? 1 : 0),
				gNewDocId = Guid.Empty,
				PartitionsToDelete = null,
				FileFragmentPartitionsToDelete = null,
				FileFragmentIdToCheck = -1L,
				PartitionIdToCheck = byte.MaxValue,
				virusStatus = 0,
				VirusVendorId = 0,
				BITSSessionId = bitsSessionId,
				OriginatorId = originatorId
			};
			Web.Request.PutFile(Web.Url, webRelativeUrl, (file != null) ? lockBytes : null, (file != null) ? num : spmgr.OutputLength, spmgr, sPFileStream?.LockBytes, sfsp, out fileProps, out var pdwVirusCheckStatus, out virusCheckMessage, out etagNew, out piLevel, out var pbIgnoredReqProps);
			ignoredRequiredProps = pbIgnoredReqProps != 0;
			virusCheckStatus = (SPVirusCheckStatus)pdwVirusCheckStatus;
			PerfFileTransfer usageEvent = new PerfFileTransfer(pIsUpload: true, num, fileOpt, flag, flag2);
			SPSimpleUsageEventLog.WriteLog(usageEvent);
		}
		catch (Exception ex)
		{
			SPFile sPFile = null;
			try
			{
				sPFile = Web.GetFile(webRelativeUrl);
			}
			catch (Exception)
			{
				sPFile = null;
			}
			if (ex is SPException ex3 && (ex3.ErrorCode == -2147023080 || ex3.ErrorCode == -2130239147 || ex3.ErrorCode == -2130245277 || ex3.ErrorCode == -2130575282))
			{
				SPUtility.SetupOverQuotaWorkItem(Web);
				ULS.SendTraceTag(5637528u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "SpFileCollection created over quota work item for web {0}", Web.ID);
			}
			else
			{
				ULS.SendTraceTag(5898644u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "Exception : {0}", ex.ToString());
			}
			ULS.PerfmonIncrement(PCID.SPFileCollectionAddFail, 1L);
			if (sPFile != null && sPFile.Exists)
			{
				throw sPFile.MakeException(ex);
			}
			throw;
		}
		finally
		{
			outStream?.Close();
			sPFileStream?.Close();
			SetParentFolderAsDirty();
		}
		ULS.PerfmonIncrement(PCID.SPFileCollectionAddSuccess, 1L);
		SPFile file2 = Web.GetFile(webRelativeUrl, piLevel);
		SPFile.WriteFileActivityLog(file2, "FileUploaded", null);
		ShortcutLinkUtilities.UpdateIfShortcutLink(file2);
		return file2;
	}

	internal SPFile AddGhosted(string sourceFilePath, string targetFilePath, bool bIsPublishing)
	{
		bool flag = false;
		Guid pguidDocId = Guid.NewGuid();
		if (string.IsNullOrEmpty(sourceFilePath))
		{
			SPUtility.ThrowArgumentExceptionWithTraceTag(859204472u, ULSCat.msoulscat_WSS_Files, "sourceFilePath", typeof(ArgumentNullException));
		}
		if (string.IsNullOrEmpty(targetFilePath))
		{
			SPUtility.ThrowArgumentExceptionWithTraceTag(859204474u, ULSCat.msoulscat_WSS_Files, "targetFilePath", typeof(ArgumentNullException));
		}
		if (!targetFilePath.StartsWith("/"))
		{
			SPUtility.ThrowArgumentExceptionWithTraceTag(859204706u, ULSCat.msoulscat_WSS_Files, "targetFilePath", typeof(ArgumentException), "ServerRelativeUrlRequired", "targetFilePath");
		}
		if (Folder == null)
		{
			SPUtility.ThrowSPExceptionWithTraceTag(859204712u, ULSCat.msoulscat_WSS_Files, "CantCreateSPFileWithoutSPFolder", targetFilePath);
		}
		flag = InDocumentLibrary;
		Guid pguidListId;
		if (flag)
		{
			pguidListId = Folder.ContainingDocumentLibrary;
			string text = string.Concat(Folder.ParentList.RootFolder, "/", "Forms");
			if (SPUtility.StsCompareStrings(Folder.Url, text) || SPUtility.StsStartsWith(Folder.Url, text + "/"))
			{
				flag = false;
			}
		}
		else
		{
			if (Folder.ParentList == null)
			{
				SPUtility.ThrowSPExceptionWithTraceTag(859204713u, ULSCat.msoulscat_WSS_Files, "CantCreateSPFileWithTemplateWithoutList", targetFilePath);
			}
			pguidListId = Folder.ParentList.ID;
		}
		if (pguidListId.Equals(Guid.Empty))
		{
			SPUtility.ThrowSPExceptionWithTraceTag(859204714u, ULSCat.msoulscat_WSS_Files, "CantCreateSPFileWithTemplateWithoutList", targetFilePath);
		}
		ULS.SendTraceTag(2020434538u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, "Attempting to create ghosted file: source: {0}, target: {1}, list: {2}", sourceFilePath, targetFilePath, pguidListId.ToString("B"));
		try
		{
			Web.Request.SetGhostedFile(sourceFilePath, (byte)Web.Site.CompatibilityLevel, 0, ref pguidListId, ref pguidDocId, 0, 0, null, targetFilePath, Web.GetWebRelativeUrlFromUrl(targetFilePath), flag, isMigration: false, bIsPublishing, null);
		}
		catch (SPException ex)
		{
			if (SPWin32ErrorHelper.HresultFromWin32(80u) == (uint)ex.ErrorCode)
			{
				SPUtility.TraceMessageFromResourceWithTraceTag(964326245u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "DataFileExists", targetFilePath);
			}
			throw;
		}
		finally
		{
			SetParentFolderAsDirty();
		}
		return new SPFile(Web, pguidDocId);
	}

	/// <summary>Deletes the file located at the specified URL. </summary>
	/// <param name="urlOfFile">A string that contains the URL of the file to delete. For information about the forms of URLs used in Windows SharePoint Services, see Forms of URL Strings.</param>
	public void Delete(string urlOfFile)
	{
		this[urlOfFile].Delete();
	}

	private void ValidateUser(SPUser user)
	{
		if (user != null && user.SiteId != Web.Site.ID)
		{
			throw SPUtility.GetStandardArgumentException("user");
		}
	}
}
