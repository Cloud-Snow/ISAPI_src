using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;
using System.Xml;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.CoordinatedStreamBuffer;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Deployment;

internal sealed class FileSerializer : DeploymentSerializationSurrogate
{
	internal static FileInfo GetFileInfo(ImportStreamingContext importContext, string fileName)
	{
		ImportDataFileManager importFileManager = importContext.ImportFileManager;
		string fileName2 = Path.Combine(importFileManager.DataFilePath, fileName);
		return new FileInfo(fileName2);
	}

	internal static void CheckUpdateVersion(SPImportSettings settings, bool isSystemObject, ref bool existsInDb, ref bool isFirstVersion, out bool delete)
	{
		delete = false;
		if (existsInDb && isFirstVersion)
		{
			switch (settings.UpdateVersions)
			{
			case SPUpdateVersions.Append:
				isFirstVersion = false;
				break;
			case SPUpdateVersions.Overwrite:
				if (!isSystemObject)
				{
					delete = true;
					existsInDb = false;
				}
				break;
			}
		}
		if (!existsInDb && !isFirstVersion)
		{
			isFirstVersion = true;
		}
	}

	public override object SetObjectData(object obj, SerializationInfo info, StreamingContext context, ISurrogateSelector selector)
	{
		InitializeImport(info, context.Context as ImportStreamingContext);
		if (HandleDelete(obj as DeploymentObject))
		{
			return null;
		}
		Guid guid = new Guid(info.GetString("Id"));
		if (IsListItem(base.InfoHelper))
		{
			base.ImportObjectManager.FileInfoCache.Add(guid, base.InfoHelper);
			return null;
		}
		string text = info.GetString("Url");
		InitializeLoggerObject(SPDeploymentObjectType.File, "Url");
		base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, SPResource.GetString("ImportingFromUrl", text));
		if (base.InfoHelper.Contains("FailureMessage"))
		{
			string message = SPResource.GetString("ImportedItemFailedOnExport", info.GetString("FailureMessage"));
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, message);
			return null;
		}
		bool fileExistsInDb = false;
		bool isDeleted = false;
		string destFileUrl = null;
		SPWeb parentWeb = GetParentWeb(base.InfoHelper);
		SPFile file = GetFile(parentWeb, out isDeleted, out fileExistsInDb, out destFileUrl);
		base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, SPResource.GetString("ImportingToUrl", destFileUrl));
		Guid targetId = base.ImportObjectManager.GetTargetId(guid);
		if (!ShouldImportFile(fileExistsInDb, isDeleted, parentWeb))
		{
			if (!isDeleted)
			{
				return null;
			}
			return file;
		}
		return CreateOrUpdateFileAndAssocData(file, base.LoggerObject, parentWeb, targetId, ref destFileUrl, fileExistsInDb, base.InfoHelper, base.InfoHelper, context, selector);
	}

	private static bool IsListItem(SerializationInfoHelper infoHelper)
	{
		bool result = false;
		if (infoHelper.Contains("ListId") && infoHelper.Contains("ListItemIntId"))
		{
			int num = 0;
			num = infoHelper.Info.GetInt32("ListItemIntId");
			if (num > 0)
			{
				result = true;
			}
		}
		else if (infoHelper.Contains("ListId") && infoHelper.Contains("InDocumentLibrary"))
		{
			result = true;
		}
		return result;
	}

	private bool ShouldImportFile(bool fileExistsInDb, bool isDeleted, SPWeb web)
	{
		bool result = true;
		SerializationInfo info = base.InfoHelper.Info;
		if (fileExistsInDb)
		{
			if (isDeleted)
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, SPResource.GetString("ItemAlreadyExistsInRecycleBin"));
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Warning, base.LoggerObject, SPResource.GetString("ImportIgnoringItem"));
				result = false;
			}
			else if (base.ImportSettings.UpdateVersions == SPUpdateVersions.Ignore)
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, SPResource.GetString("IgnoringItem"));
				result = false;
			}
		}
		bool flag = false;
		string value = string.Empty;
		string value2 = null;
		bool flag2 = base.InfoHelper.Contains("Versions");
		if (base.InfoHelper.Contains("IsGhosted"))
		{
			flag = info.GetBoolean("IsGhosted");
		}
		if (base.InfoHelper.Contains("SetupPath"))
		{
			value = info.GetString("SetupPath");
		}
		if (base.InfoHelper.Contains("FileValue"))
		{
			value2 = info.GetString("FileValue");
		}
		if (!flag2 && string.IsNullOrEmpty(value2))
		{
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, SPResource.GetString("IgnoringItem"));
			result = false;
		}
		if (!SecurityCheck.OnFileImport(base.ImportContext, flag && !string.IsNullOrEmpty(value), fileExistsInDb, web, null))
		{
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Warning, base.LoggerObject, SPResource.GetString("AccessDenied"));
			result = false;
		}
		return result;
	}

	internal static SPFile CreateOrUpdateFileAndAssocData(object fileOrListItem, SPLoggerObject loggerObject, SPWeb web, Guid id, ref string fileUrl, bool fileExistsInDb, SerializationInfoHelper infoHelper, SerializationInfoHelper infoHelperListitem, StreamingContext context, ISurrogateSelector selector)
	{
		SPFile sPFile = null;
		sPFile = (infoHelper.Contains("Versions") ? CreateOrUpdateFileVersions(fileOrListItem, loggerObject, web, id, ref fileUrl, fileExistsInDb, infoHelper, context) : CreateOrUpdateFile(fileOrListItem, loggerObject, web, id, ref fileUrl, fileExistsInDb, isFirstVersion: true, hasWebParts: false, infoHelper, infoHelperListitem, context));
		if (sPFile != null)
		{
			UpdateFileAssocData(sPFile, loggerObject, web, id, fileUrl, infoHelper, context, selector);
		}
		return sPFile;
	}

	internal static SPFile CreateOrUpdateFile(object fileOrListItem, SPLoggerObject loggerObject, SPWeb web, Guid id, ref string fileUrl, bool fileExistsInDb, bool isFirstVersion, bool hasWebParts, SerializationInfoHelper infoHelper, SerializationInfoHelper infoHelperListitem, StreamingContext context)
	{
		ImportStreamingContext importStreamingContext = context.Context as ImportStreamingContext;
		ImportObjectManager objectManager = importStreamingContext.ObjectManager;
		SPImportSettings settings = importStreamingContext.Settings;
		SerializationInfo info = infoHelper.Info;
		new Guid(infoHelper.Info.GetString("Id"));
		bool flag = false;
		string value = string.Empty;
		SPFile sPFile = fileOrListItem as SPFile;
		if (infoHelper.Contains("IsGhosted"))
		{
			flag = info.GetBoolean("IsGhosted");
		}
		if (infoHelper.Contains("SetupPath"))
		{
			value = info.GetString("SetupPath");
		}
		bool isSystemObject = IsSystemFile(objectManager, id);
		if (IsListItem(infoHelper) || fileOrListItem is SPListItem)
		{
			CheckUpdateVersion(settings, isSystemObject, ref fileExistsInDb, ref isFirstVersion, out var delete);
			if (delete && !DeleteFileForOverride(loggerObject, web, fileUrl, settings))
			{
				fileExistsInDb = true;
				isFirstVersion = false;
				delete = false;
			}
			if (fileExistsInDb && hasWebParts)
			{
				int num = 0;
				string value2 = info.GetString("Version");
				num = GetVersionFromVersionString(value2);
				if (num % SPFile.MAX_MINORVERSION == 0)
				{
					WebPartSerializer webPartSerializer = new WebPartSerializer();
					webPartSerializer.DeleteMinorWebParts(objectManager, id);
				}
			}
		}
		if (flag && !string.IsNullOrEmpty(value))
		{
			sPFile = SetGhostedFile(fileOrListItem, loggerObject, web, id, fileUrl, infoHelper, infoHelperListitem, fileExistsInDb, context);
			if (fileExistsInDb && settings.RetainObjectIdentity && sPFile != null)
			{
				fileUrl = sPFile.ServerRelativeUrl;
			}
		}
		else
		{
			sPFile = UploadFileData(fileOrListItem, loggerObject, web, id, fileUrl, fileExistsInDb, infoHelper, infoHelperListitem, GetMetaInfo(infoHelper), context);
		}
		if (!fileUrl.Contains("/_w/") && !fileUrl.Contains("/_t/"))
		{
			fileUrl = RenameFileIfNeeded(sPFile, loggerObject, fileUrl, web, infoHelper, objectManager);
		}
		return sPFile;
	}

	private static SPFile SetGhostedFile(object fileOrListItem, SPLoggerObject loggerObject, SPWeb web, Guid existId, string fileUrl, SerializationInfoHelper infoHelper, SerializationInfoHelper infoHelperListitem, bool fileExistsInDb, StreamingContext context)
	{
		ImportStreamingContext importStreamingContext = context.Context as ImportStreamingContext;
		ImportObjectManager objectManager = importStreamingContext.ObjectManager;
		SPImportSettings settings = importStreamingContext.Settings;
		string text = infoHelper.Info.GetString("SetupPath");
		SPListItem sPListItem = fileOrListItem as SPListItem;
		byte b = (byte)web.Site.CompatibilityLevel;
		bool flag = false;
		Guid pguidDocId = Guid.Empty;
		if (!fileExistsInDb)
		{
			bool disableAfterEvents = false;
			bool useSecurityMappingDirectly = objectManager.ImportSettings.UseSecurityMappingDirectly;
			bool preserveDeletedUserMetadataReferences = objectManager.ImportSettings.PreserveDeletedUserMetadataReferences;
			try
			{
				int iAuthorId = 0;
				string authorLogin = null;
				try
				{
					if (preserveDeletedUserMetadataReferences)
					{
						string value = infoHelper.Info.GetString("SetupPathUser");
						int sourceUserId = Convert.ToInt32(value, CultureInfo.InvariantCulture);
						ImportObjectManager.ImportUser importUser = objectManager.GetImportUser(sourceUserId);
						if (importUser != null)
						{
							iAuthorId = importUser.DestId;
							authorLogin = importUser.Login;
						}
					}
					else
					{
						SPUser sPUser = null;
						sPUser = objectManager.GetUser(infoHelper, web, "SetupPathUser");
						if (sPUser != null)
						{
							iAuthorId = sPUser.ID;
							authorLogin = sPUser.LoginName;
						}
					}
				}
				catch (SPException ex)
				{
					ULS.SendTraceTag(2885656u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Exception getting user for Author field for FileSerializer. UseSecurityMappingDirectly = {0}. {1}", useSecurityMappingDirectly.ToString(), ex.ToString());
					if (!useSecurityMappingDirectly)
					{
						throw;
					}
				}
				int iVersion = 0;
				if (infoHelper.Contains("Version"))
				{
					string value2 = infoHelper.Info.GetString("Version");
					iVersion = GetVersionFromVersionString(value2);
				}
				MetaInfoHandler metaInfo = GetMetaInfo(infoHelper);
				metaInfo.ScrubClean();
				string text2 = metaInfo.ToString();
				object varProperties = null;
				if (!string.IsNullOrEmpty(text2))
				{
					varProperties = web.Request.ParseMetaInfo(text2);
				}
				Guid empty = Guid.Empty;
				bool flag2 = false;
				string targetUrlWebRelative = web.Url;
				int lDoclibRowId = 0;
				if (sPListItem != null)
				{
					empty = sPListItem.ParentList.ID;
					targetUrlWebRelative = web.GetWebRelativeUrlFromUrl(fileUrl);
					lDoclibRowId = sPListItem.ID;
					flag2 = true;
					web.Request.SetVar(web.Url, "IgnoreDeletedFields", "TRUE");
				}
				else
				{
					empty = GetListId(infoHelper, web, objectManager);
				}
				if (!flag2 && empty != Guid.Empty)
				{
					string value3 = null;
					if (!objectManager.ListIdToRootFolderUrlMap.TryGetValue(empty, out value3))
					{
						SqlSession readOnlySqlSession = objectManager.ReadOnlySqlSession;
						SqlParameter Url;
						using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_DeplGetDocLibRootFolderUrl(web.Site.ID, empty, out Url);
						readOnlySqlSession.ExecuteNonQuery(sPSqlCommand);
						object value4 = Url.Value;
						value3 = value4.ToString();
						objectManager.ListIdToRootFolderUrlMap[empty] = value3;
					}
					if (!string.IsNullOrEmpty(value3) && !fileUrl.StartsWith("/" + value3 + "/Forms/", StringComparison.OrdinalIgnoreCase))
					{
						flag2 = true;
						targetUrlWebRelative = web.GetWebRelativeUrlFromUrl(fileUrl);
					}
				}
				Guid objectId = new Guid(infoHelper.Info.GetString("Id"));
				pguidDocId = objectManager.GetTargetId(objectId);
				disableAfterEvents = web.Request.SetDisableAfterEvents(objectManager.ImportSettings.SuppressAfterEvents);
				web.Request.SetGhostedFile(text, b, iVersion, ref empty, ref pguidDocId, lDoclibRowId, iAuthorId, authorLogin, fileUrl, targetUrlWebRelative, flag2, isMigration: true, isPublishing: false, varProperties);
			}
			catch (Exception exception)
			{
				settings.Logger.Log(DeploymentLogSeverity.Verbose, loggerObject, string.Format(CultureInfo.InvariantCulture, "{0} {1}", new object[2] { text, b }));
				settings.Logger.Log(DeploymentLogSeverity.Error, loggerObject, exception, throwNewException: false);
				if (settings.HaltOnNonfatalError)
				{
					throw;
				}
				return null;
			}
			finally
			{
				web.Request.SetDisableAfterEvents(disableAfterEvents);
			}
		}
		else
		{
			if (sPListItem != null)
			{
				bool bPublish = false;
				if (infoHelper.Contains("Version"))
				{
					int num = 0;
					string value5 = infoHelper.Info.GetString("Version");
					num = GetVersionFromVersionString(value5);
					if (num % SPFile.MAX_MINORVERSION == 0)
					{
						bPublish = true;
					}
				}
				int ulID = sPListItem.ID;
				object objAttachmentNames = null;
				object objAttachmentContents = null;
				if (text != sPListItem.File.SetupPath)
				{
					flag = true;
				}
				try
				{
					bool enableVersioning = sPListItem.ParentList.EnableVersioning;
					sPListItem.AddOrUpdateItem(bAdd: false, bSystem: false, bPreserveItemVersion: false, !enableVersioning, bMigration: true, bPublish, bCheckOut: false, bCheckin: false, Guid.Empty, ref ulID, ref objAttachmentNames, ref objAttachmentContents, settings.SuppressAfterEvents);
				}
				catch (Exception exception2)
				{
					settings.Logger.Log(DeploymentLogSeverity.Warning, loggerObject, exception2, throwNewException: false);
					if (settings.HaltOnWarning)
					{
						throw;
					}
				}
			}
			try
			{
				SPFile sPFile = fileOrListItem as SPFile;
				if (sPFile == null)
				{
					string webRelativeUrlFromUrl = web.GetWebRelativeUrlFromUrl(fileUrl);
					sPFile = new SPFile(web, webRelativeUrlFromUrl);
				}
				if (text != sPFile.SetupPath)
				{
					flag = true;
				}
				sPFile.RevertContentStream();
			}
			catch (Exception exception3)
			{
				settings.Logger.Log(DeploymentLogSeverity.Warning, loggerObject, exception3, throwNewException: false);
				if (settings.HaltOnWarning)
				{
					throw;
				}
				return null;
			}
		}
		if (flag)
		{
			if (pguidDocId == Guid.Empty)
			{
				pguidDocId = existId;
			}
			UploadFileData(fileOrListItem, loggerObject, web, pguidDocId, fileUrl, fileExistsInDb: true, infoHelper, infoHelperListitem, GetMetaInfo(infoHelper), context);
		}
		if (fileExistsInDb && settings.RetainObjectIdentity)
		{
			return new SPFile(web, existId);
		}
		return new SPFile(web, web.GetWebRelativeUrlFromUrl(fileUrl));
	}

	internal static SPUser GetUserFromXml(XmlElement element, SPImportSettings settings, SPWeb web, string attributeName, ImportObjectManager objectManager)
	{
		SPUser result = null;
		if (objectManager.ShouldImportAuthorEditorInfo() && element.HasAttribute(attributeName))
		{
			string attribute = element.GetAttribute(attributeName);
			int userid = Convert.ToInt32(attribute, CultureInfo.InvariantCulture);
			int num = objectManager.ConvertToDestUserId(userid);
			if (num != -1)
			{
				try
				{
					result = web.SiteUsers.GetByID(num);
				}
				catch (SPException exception)
				{
					result = null;
					settings.Logger.Log(DeploymentLogSeverity.Warning, exception, throwNewException: false);
					if (settings.HaltOnWarning)
					{
						throw;
					}
				}
			}
		}
		return result;
	}

	internal static int GetUserIdFromXml(XmlElement element, string attributeName)
	{
		int result = 0;
		if (element.HasAttribute(attributeName))
		{
			string attribute = element.GetAttribute(attributeName);
			result = Convert.ToInt32(attribute, CultureInfo.InvariantCulture);
		}
		return result;
	}

	internal static MetaInfoHandler GetMetaInfo(SerializationInfoHelper infoHelper)
	{
		MetaInfoHandler metaInfoHandler = new MetaInfoHandler();
		SerializationInfo info = infoHelper.Info;
		if (!infoHelper.Contains("Properties"))
		{
			return metaInfoHandler;
		}
		ArrayList arrayList = (ArrayList)info.GetValue("Properties", typeof(ArrayList));
		if (arrayList == null)
		{
			return metaInfoHandler;
		}
		foreach (object item in arrayList)
		{
			SerializationInfoHelper infoHelper2 = new SerializationInfoHelper((SerializationInfo)item);
			MetaInfoProperty property = new MetaInfoProperty(infoHelper2);
			metaInfoHandler.Add(property);
		}
		metaInfoHandler.ScrubClean();
		return metaInfoHandler;
	}

	internal static bool CheckInFile(SPFile file, SPLoggerObject loggerObject, int editorId, SPImportSettings settings)
	{
		if (file != null && file.Level == SPFileLevel.Checkout)
		{
			try
			{
				settings.Logger.Log(DeploymentLogSeverity.Verbose, loggerObject, SPResource.GetString("PageStateWaitScreenCheckingIn"));
				file.CheckIn(SPResource.GetString("DeploymentForcingCheckin"), SPCheckinType.MinorCheckIn, bIsMigrate: true, editorId);
			}
			catch (Exception innerEx)
			{
				SPException ex = new SPException(SPResource.GetString("CannotForceCheckinFile"), innerEx);
				settings.Logger.Log(DeploymentLogSeverity.Error, loggerObject, ex, throwNewException: false);
				if (settings.HaltOnNonfatalError)
				{
					throw ex;
				}
				return false;
			}
		}
		return true;
	}

	internal static SPFileStream GetTargetFileStream(SPImportSettings settings, FileInfo fileInfo, string fileValue, SPWeb web, SPLoggerObject loggerObject)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (fileInfo == null)
		{
			return new SPFileStream(web, 0);
		}
		if (settings.UseBlob == BlobType.Blob)
		{
			if (string.IsNullOrEmpty(fileValue))
			{
				return new SPFileStream(web, 0);
			}
			try
			{
				MemoryStream memoryStream = new MemoryStream();
				settings.AzureHelper.DownloadToStreamRequireSnapshot(settings.AzureContainerSourceUri, fileValue, memoryStream, out var dateTimeOffset, out var contentMD);
				settings.Logger.Log(DeploymentLogSeverity.Important, loggerObject, string.Format(CultureInfo.InvariantCulture, "{0} SnapShotTime == {1}, MD5 == {2}", new object[3] { fileValue, dateTimeOffset, contentMD }));
				return SPFile.CloneStreamToSPFileStream(web, memoryStream, memoryStream.Length);
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(6553802u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, fileValue + " : Streaming from blob failed inexpectedly with error {0}", ex.ToString());
				settings.Logger.Log(DeploymentLogSeverity.Error, loggerObject, ex, throwNewException: false);
				settings.Logger.Log(DeploymentLogSeverity.Error, loggerObject, fileValue + ": failed to stream due to Azure Exception");
				return null;
			}
		}
		using Stream stream = fileInfo.OpenRead();
		return SPFile.CloneStreamToSPFileStream(web, stream, stream.Length);
	}

	internal static SPFile UploadFileData(object fileOrListItem, SPLoggerObject loggerObject, SPWeb web, Guid fileId, string fileUrl, FileInfo fileInfo, string fileValue, int authorId, string authorLoginName, int editorId, string editorLoginName, string checkinComment, DateTime timeCreated, DateTime timeLastModified, MetaInfoHandler metaInfo, int iVersion, bool isFirstVersion, int listItemId, string listInternalName, ImportObjectManager objectManager)
	{
		SPImportSettings importSettings = objectManager.ImportSettings;
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (fileOrListItem == null)
		{
			throw new ArgumentNullException("fileOrListItem");
		}
		SPFile file = fileOrListItem as SPFile;
		using SPFileStream sPFileStream = GetTargetFileStream(importSettings, fileInfo, fileValue, web, loggerObject);
		if (importSettings.UseBlob == BlobType.File)
		{
			throw new NotImplementedException();
		}
		if (!isFirstVersion && !CheckInFile(file, loggerObject, editorId, importSettings))
		{
			return null;
		}
		return CreateOrUpdateFileWithGuid(sPFileStream, loggerObject, web, fileId, fileUrl, authorId, authorLoginName, editorId, editorLoginName, checkinComment, timeCreated, timeLastModified, metaInfo, (int)sPFileStream.Length, iVersion, isFirstVersion, importSettings, listItemId, listInternalName, objectManager);
	}

	private static SPFile CreateOrUpdateFileWithGuid(SPFileStream spstm, SPLoggerObject loggerObject, SPWeb web, Guid fileId, string fileUrl, int authorId, string authorLoginName, int editorId, string editorLoginName, string checkinComment, DateTime timeCreated, DateTime timeLastModified, MetaInfoHandler metaInfo, int length, int iVersion, bool isFirstVersion, SPImportSettings settings, int listItemId, string listInternalName, ImportObjectManager objectManager)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = (settings.IsMigrationJob ? new SPReliabilityMonitor("FileSerializer_Create", TaggingUtilities.ReserveTag(6865954u), TaggingUtilities.ReserveTag(6865955u), TaggingUtilities.ReserveTag(6865984u), settings.JobId.ToString(), settings.SubscriptionId, null, null, SPLogType.Diagnostic) : null);
		Microsoft.SharePoint.CoordinatedStreamBuffer.ILockBytes lockBytes = spstm.LockBytes;
		SPFile sPFile = null;
		string text = metaInfo.ToString();
		object varProperties = null;
		if (!string.IsNullOrEmpty(text))
		{
			varProperties = web.Request.ParseMetaInfo(text);
		}
		string webRelativeUrlFromUrl = web.GetWebRelativeUrlFromUrl(fileUrl);
		bool disableAfterEvents = false;
		try
		{
			disableAfterEvents = web.Request.SetDisableAfterEvents(settings.SuppressAfterEvents);
			web.Request.CreateOrUpdateFileAndItem(web.Url, webRelativeUrlFromUrl, ref fileId, lockBytes, length, (!isFirstVersion) ? 1 : 0, authorLoginName, editorLoginName, authorId, editorId, iVersion, (timeCreated == DateTime.MinValue) ? null : ((object)(ulong)timeCreated.Ticks), (timeLastModified == DateTime.MinValue) ? null : ((object)(ulong)timeLastModified.Ticks), varProperties, checkinComment, listItemId, listInternalName, out var pdwVirusCheckStatus, out var pVirusCheckMessage);
			if ((byte)pdwVirusCheckStatus != 0 && (byte)pdwVirusCheckStatus != 3)
			{
				settings.Logger.Log(DeploymentLogSeverity.Error, loggerObject, pVirusCheckMessage);
				throw new SPException(pVirusCheckMessage);
			}
			settings.Logger.Statistics.AddToByteProcessed(length);
			settings.Logger.Statistics.IncrementFile();
			sPFile = new SPFile(web, webRelativeUrlFromUrl);
			sPReliabilityMonitor?.Success(new Dictionary<string, object>
			{
				{ "FileSize", sPFile.Length },
				{
					"FileExt",
					Path.GetExtension(sPFile.Name)
				}
			});
		}
		catch (UnauthorizedAccessException innerEx)
		{
			SPException ex = new SPException(SPResource.GetString("AccessDenied"), innerEx);
			settings.Logger.Log(DeploymentLogSeverity.Warning, loggerObject, ex, throwNewException: false);
			sPReliabilityMonitor?.ExpectedFailure(TaggingUtilities.ReserveTag(6865985u), ex);
			if (settings.HaltOnWarning)
			{
				throw ex;
			}
			sPFile = null;
		}
		catch (Exception ex2)
		{
			SPException ex3 = ex2 as SPException;
			if (ex3 != null && (ex3.ErrorCode == -2130245363 || ex3.ErrorCode == -2130575257))
			{
				sPReliabilityMonitor?.ExpectedFailure(TaggingUtilities.ReserveTag(6865986u), ex2);
				if (webRelativeUrlFromUrl.Contains("/_w/") || webRelativeUrlFromUrl.Contains("/_t/"))
				{
					settings.Logger.Log(DeploymentLogSeverity.Verbose, loggerObject, ex2, throwNewException: false);
					return null;
				}
			}
			if (ex3 != null && (ex3.ErrorCode == -2130246326 || ex3.ErrorCode == -2147352567 || ex3.ErrorCode == -2147286782) && objectManager.SetRetryState(ex3.ErrorCode))
			{
				return null;
			}
			settings.Logger.Log(DeploymentLogSeverity.Error, loggerObject, ex2, throwNewException: false);
			sPReliabilityMonitor?.UnexpectedFailure(TaggingUtilities.ReserveTag(6865987u), ex2);
			if (settings.HaltOnNonfatalError)
			{
				throw;
			}
			sPFile = null;
		}
		finally
		{
			web.Request.SetDisableAfterEvents(disableAfterEvents);
		}
		return sPFile;
	}

	private static bool DeleteFileForOverride(SPLoggerObject loggerObject, SPWeb web, string fileUrl, SPImportSettings settings)
	{
		bool result = false;
		bool disableAfterEvents = false;
		try
		{
			string webRelativeUrlFromUrl = web.GetWebRelativeUrlFromUrl(fileUrl);
			settings.Logger.Log(DeploymentLogSeverity.Verbose, loggerObject, SPResource.GetString("DeletingItem"));
			Guid pgOriginatorId = Guid.Empty;
			disableAfterEvents = web.Request.SetDisableAfterEvents(settings.SuppressAfterEvents);
			web.Request.DeleteUrl(web.Url, webRelativeUrlFromUrl, DeleteFlags.DelFlag_None, null, 3u, ref pgOriginatorId, out var _);
			result = true;
		}
		catch (Exception innerEx)
		{
			SPException ex = new SPException(SPResource.GetString("CannotDeleteFile"), innerEx);
			settings.Logger.Log(DeploymentLogSeverity.Warning, loggerObject, ex, throwNewException: false);
			if (settings.HaltOnWarning)
			{
				throw ex;
			}
			result = false;
		}
		finally
		{
			web.Request.SetDisableAfterEvents(disableAfterEvents);
		}
		return result;
	}

	internal static SPFile UploadFileData(object fileOrListItem, SPLoggerObject loggerObject, SPWeb web, Guid id, string fileUrl, bool fileExistsInDb, SerializationInfoHelper infoHelper, SerializationInfoHelper infoHelperListitem, MetaInfoHandler metaInfo, StreamingContext context)
	{
		SerializationInfo info = infoHelper.Info;
		ImportStreamingContext importStreamingContext = context.Context as ImportStreamingContext;
		ImportObjectManager objectManager = importStreamingContext.ObjectManager;
		string text = info.GetString("FileValue");
		FileInfo fileInfo = GetFileInfo(importStreamingContext, text);
		int authorId = 0;
		int editorId = 0;
		string authorLoginName = null;
		string editorLoginName = null;
		if (objectManager.ImportSettings.PreserveDeletedUserMetadataReferences)
		{
			ImportObjectManager.ImportUser importUser = objectManager.GetImportUser(infoHelperListitem, web, "Author");
			if (importUser != null)
			{
				authorId = importUser.DestId;
				authorLoginName = importUser.Login;
			}
			ImportObjectManager.ImportUser importUser2 = objectManager.GetImportUser(infoHelperListitem, web, "ModifiedBy");
			if (importUser2 != null)
			{
				editorId = importUser2.DestId;
				editorLoginName = importUser2.Login;
			}
		}
		else
		{
			SPUser user = objectManager.GetUser(infoHelperListitem, web, "Author");
			if (user != null)
			{
				authorId = user.ID;
				authorLoginName = user.LoginName;
			}
			SPUser user2 = objectManager.GetUser(infoHelperListitem, web, "ModifiedBy");
			if (user2 != null)
			{
				editorId = user2.ID;
				editorLoginName = user2.LoginName;
			}
		}
		DateTime timeCreated = DateTime.MinValue;
		DateTime timeLastModified = DateTime.MinValue;
		string checkinComment = null;
		string text2 = info.GetString("Version");
		int versionFromVersionString = GetVersionFromVersionString(text2);
		int listItemId = 0;
		string listInternalName = null;
		SPListItem sPListItem = fileOrListItem as SPListItem;
		if (objectManager.ShouldImportAuthorEditorInfo())
		{
			if (sPListItem != null)
			{
				timeLastModified = (DateTime)sPListItem["Modified"];
			}
			else if (infoHelper.Contains("TimeLastModified"))
			{
				timeLastModified = info.GetDateTime("TimeLastModified");
			}
			if (sPListItem != null)
			{
				timeCreated = (DateTime)sPListItem["Created"];
			}
			else if (infoHelper.Contains("TimeCreated"))
			{
				timeCreated = info.GetDateTime("TimeCreated");
			}
		}
		if (infoHelper.Contains("CheckinComment"))
		{
			checkinComment = info.GetString("CheckinComment");
		}
		if (sPListItem != null)
		{
			listItemId = sPListItem.ID;
			listInternalName = sPListItem.ParentList.InternalName;
			string text3 = infoHelperListitem.Info.GetString("Version");
			if (!text2.Equals(text3))
			{
				SPException ex = new SPException(string.Format(CultureInfo.InvariantCulture, "Cannot import version {0} because only version {1} was exported.", new object[2] { text3, text2 }));
				objectManager.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, loggerObject, ex, throwNewException: false);
				if (objectManager.ImportSettings.HaltOnNonfatalError)
				{
					throw ex;
				}
				return null;
			}
		}
		else
		{
			Guid listId = GetListId(infoHelper, web, objectManager);
			if (!listId.Equals(Guid.Empty) && IsListItem(infoHelper))
			{
				listInternalName = listId.ToString("B").ToUpper(CultureInfo.InvariantCulture);
			}
		}
		return UploadFileData(fileOrListItem, loggerObject, web, id, fileUrl, fileInfo, text, authorId, authorLoginName, editorId, editorLoginName, checkinComment, timeCreated, timeLastModified, metaInfo, versionFromVersionString, !fileExistsInDb, listItemId, listInternalName, objectManager);
	}

	private static ArrayList GetFileVersionList(SerializationInfoHelper fileInfoHelper)
	{
		ArrayList arrayList = null;
		if (fileInfoHelper.Contains("Versions"))
		{
			arrayList = (ArrayList)fileInfoHelper.Info.GetValue("Versions", typeof(ArrayList));
		}
		else
		{
			arrayList = new ArrayList();
			arrayList.Add(fileInfoHelper.Info);
		}
		return arrayList;
	}

	internal static void UpdateFileAssocData(SPFile file, SPLoggerObject loggerObject, SPWeb web, Guid id, string fileUrl, SerializationInfoHelper infoHelper, StreamingContext context, ISurrogateSelector selector)
	{
		ImportStreamingContext importStreamingContext = context.Context as ImportStreamingContext;
		ImportObjectManager objectManager = importStreamingContext.ObjectManager;
		SerializationInfo info = infoHelper.Info;
		SPImportSettings settings = importStreamingContext.Settings;
		Guid guid = new Guid(infoHelper.Info.GetString("Id"));
		id = objectManager.GetTargetId(guid);
		if (infoHelper.Contains("WebParts") && !settings.IgnoreWebParts)
		{
			string linksXml = string.Empty;
			if (infoHelper.Contains("Links"))
			{
				linksXml = info.GetString("Links");
			}
			string originalParentWebUrl = null;
			if (infoHelper.Contains("ParentWebUrl"))
			{
				originalParentWebUrl = info.GetString("ParentWebUrl");
			}
			UpdateWebPartData(web, file, loggerObject, info.GetString("WebParts"), context, selector, (fileUrl == null) ? file.ServerRelativeUrl : fileUrl, id, linksXml, originalParentWebUrl);
		}
		else if (!settings.IgnoreWebParts && file != null && file.ServerRelativeUrl.EndsWith(".aspx", StringComparison.OrdinalIgnoreCase))
		{
			bool flag = infoHelper.Contains("Versions");
			bool flag2 = false;
			bool flag3 = false;
			if (!flag)
			{
				int versionFromVersionString = GetVersionFromVersionString(info.GetString("Version"));
				if (versionFromVersionString % SPFile.MAX_MINORVERSION == 0)
				{
					flag3 = true;
				}
				else
				{
					flag2 = true;
				}
			}
			else
			{
				ArrayList fileVersionList = GetFileVersionList(infoHelper);
				foreach (SerializationInfo item in fileVersionList)
				{
					int versionFromVersionString2 = GetVersionFromVersionString(item.GetString("Version"));
					if (versionFromVersionString2 % SPFile.MAX_MINORVERSION == 0)
					{
						flag3 = true;
					}
					else
					{
						flag2 = true;
					}
				}
			}
			WebPartSerializer webPartSerializer = new WebPartSerializer();
			if (flag2 && !flag3)
			{
				webPartSerializer.DeleteMinorWebParts(((ImportStreamingContext)context.Context).ObjectManager, id);
			}
			else
			{
				webPartSerializer.DeleteAllWebParts(((ImportStreamingContext)context.Context).ObjectManager, id);
			}
		}
		if (infoHelper.Contains("Personalizations") && !settings.IgnoreWebParts && objectManager.ShouldImportAuthorEditorInfo())
		{
			UpdatePersonalizationData(file, info.GetString("Personalizations"), settings, context, selector);
		}
		if (infoHelper.Contains("Links") && !IsListItem(infoHelper))
		{
			UpdateLinks(file, loggerObject, info.GetString("Links"), context, selector);
		}
		if (file != null)
		{
			objectManager.MapObjectUrl(guid, (fileUrl == null) ? file.ServerRelativeUrl : fileUrl);
			objectManager.FixBrokenLinksForFile(guid, (fileUrl == null) ? file.ServerRelativeUrl : fileUrl);
		}
		if (!infoHelper.Contains("VersionEvents"))
		{
			return;
		}
		FileVersionEventSerializer fileVersionEventSerializer = new FileVersionEventSerializer();
		if (!(infoHelper.Info.GetValue("VersionEvents", typeof(ArrayList)) is ArrayList arrayList))
		{
			return;
		}
		foreach (object item2 in arrayList)
		{
			fileVersionEventSerializer.SetObjectData(file, (SerializationInfo)item2, context, selector);
		}
	}

	private static void UpdateWebPartData(SPWeb web, SPFile file, SPLoggerObject loggerObject, string webPartXml, StreamingContext context, ISurrogateSelector selector, string fileServerRelativeUrl, Guid fileId, string linksXml, string originalParentWebUrl)
	{
		ImportStreamingContext importStreamingContext = context.Context as ImportStreamingContext;
		if (webPartXml == null || file == null || importStreamingContext.Settings.IgnoreWebParts)
		{
			return;
		}
		XmlElement xmlElement = null;
		if (!string.IsNullOrEmpty(linksXml))
		{
			XmlDocument xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(linksXml)))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			xmlElement = (XmlElement)xmlDocument.FirstChild;
		}
		XmlDocument xmlDocument2 = new XmlDocument();
		using (XmlTextReader xmlTextReader2 = new XmlTextReader(new StringReader(webPartXml)))
		{
			xmlTextReader2.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument2.Load(xmlTextReader2);
		}
		WebPartSerializer webPartSerializer = new WebPartSerializer();
		importStreamingContext.Settings.Logger.Log(DeploymentLogSeverity.Progress, loggerObject, SPResource.GetString("ImportingWebParts"));
		foreach (XmlNode childNode in xmlDocument2.DocumentElement.ChildNodes)
		{
			XmlElement value = (XmlElement)childNode;
			SerializationInfo serializationInfo = new SerializationInfo(typeof(XmlElement), new FormatterConverter());
			serializationInfo.AddValue("WebPart", value);
			serializationInfo.AddValue("FileUrl", fileServerRelativeUrl);
			serializationInfo.AddValue("OriginalParentWebUrl", originalParentWebUrl);
			serializationInfo.AddValue("ParentWeb", web);
			serializationInfo.AddValue("SPLoggerObject", loggerObject);
			if (xmlElement != null)
			{
				serializationInfo.AddValue("Links", xmlElement);
			}
			webPartSerializer.SetObjectData(file, serializationInfo, context, selector);
		}
		loggerObject.Indention--;
		webPartSerializer.StopImport(importStreamingContext.ObjectManager, fileId);
	}

	private static void UpdatePersonalizationData(SPFile file, string personalizationXml, SPImportSettings settings, StreamingContext context, ISurrogateSelector selector)
	{
		if (personalizationXml == null || file == null || settings.IgnoreWebParts)
		{
			return;
		}
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(personalizationXml)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		PersonalizationSerializer personalizationSerializer = new PersonalizationSerializer();
		foreach (XmlNode childNode in xmlDocument.DocumentElement.ChildNodes)
		{
			XmlElement value = (XmlElement)childNode;
			SerializationInfo serializationInfo = new SerializationInfo(typeof(XmlElement), new FormatterConverter());
			serializationInfo.AddValue("Personalization", value);
			personalizationSerializer.SetObjectData(file, serializationInfo, context, selector);
		}
	}

	internal static SPFile CreateOrUpdateFileVersions(object fileOrListItem, SPLoggerObject loggerObject, SPWeb web, Guid id, ref string fileUrl, bool fileExistsInDb, SerializationInfoHelper infoHelper, StreamingContext context)
	{
		ImportStreamingContext importStreamingContext = context.Context as ImportStreamingContext;
		ImportObjectManager objectManager = importStreamingContext.ObjectManager;
		ArrayList fileVersionList = GetFileVersionList(infoHelper);
		SPFile sPFile = null;
		bool isFirstVersion = true;
		foreach (object item in fileVersionList)
		{
			SerializationInfo serializationInfo = (SerializationInfo)item;
			if (infoHelper.Contains("SetupPath") && !infoHelper.Contains("IsGhosted"))
			{
				string value = serializationInfo.GetString("SetupPath");
				if (!string.IsNullOrEmpty(value))
				{
					serializationInfo.AddValue("IsGhosted", value: true);
				}
			}
			string value2 = infoHelper.Info.GetString("Url");
			serializationInfo.AddValue("WebRelativeFileUrl", value2);
			SerializationInfoHelper serializationInfoHelper = new SerializationInfoHelper(serializationInfo);
			if (serializationInfoHelper.Contains("FailureMessage"))
			{
				string message = SPResource.GetString("ImportedItemFailedOnExport", serializationInfo.GetString("FailureMessage"));
				objectManager.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, loggerObject, message);
				continue;
			}
			if (infoHelper.Contains("ParentId") && !serializationInfoHelper.Contains("ParentId"))
			{
				serializationInfo.AddValue("ParentId", infoHelper.Info.GetString("ParentId"));
			}
			sPFile = CreateOrUpdateFile(fileOrListItem, loggerObject, web, id, ref fileUrl, fileExistsInDb, isFirstVersion, infoHelper.Contains("WebParts"), serializationInfoHelper, serializationInfoHelper, context);
			if (sPFile != null)
			{
				isFirstVersion = false;
				fileExistsInDb = true;
				continue;
			}
			break;
		}
		return sPFile;
	}

	internal static SPFile CreateOrUpdateFileVersion(object fileOrListItem, SPLoggerObject loggerObject, SPWeb web, Guid id, ref string fileUrl, bool fileExistsInDb, string version, bool isFirstVersion, SerializationInfoHelper infoHelper, SerializationInfoHelper infoHelperListitem, StreamingContext context, ISurrogateSelector selector)
	{
		ArrayList fileVersionList = GetFileVersionList(infoHelper);
		ImportStreamingContext importStreamingContext = context.Context as ImportStreamingContext;
		ImportObjectManager objectManager = importStreamingContext.ObjectManager;
		SPImportSettings settings = importStreamingContext.Settings;
		string empty = string.Empty;
		string originalParentWebUrl = null;
		if (infoHelper.Contains("ParentWebUrl"))
		{
			originalParentWebUrl = infoHelper.Info.GetString("ParentWebUrl");
		}
		SerializationInfoHelper listItemVersionInfo = GetListItemVersionInfo(version, infoHelperListitem);
		SPFile sPFile = null;
		bool flag = false;
		foreach (object item in fileVersionList)
		{
			SerializationInfo serializationInfo = (SerializationInfo)item;
			string text = serializationInfo.GetString("Version");
			if (string.Compare(text, version, StringComparison.OrdinalIgnoreCase) != 0)
			{
				continue;
			}
			flag = true;
			if (infoHelper.Contains("SetupPath") && !infoHelper.Contains("IsGhosted"))
			{
				string value = serializationInfo.GetString("SetupPath");
				if (!string.IsNullOrEmpty(value))
				{
					serializationInfo.AddValue("IsGhosted", value: true);
				}
			}
			objectManager.ImportSettings.Logger.Log(DeploymentLogSeverity.None, loggerObject, SPResource.GetString("ExportingFileVersion", SPResource.GetString("Importing"), text));
			string value2 = infoHelper.Info.GetString("Url");
			serializationInfo.AddValue("WebRelativeFileUrl", value2);
			SerializationInfoHelper serializationInfoHelper = new SerializationInfoHelper(serializationInfo);
			if (serializationInfoHelper.Contains("FailureMessage"))
			{
				string message = SPResource.GetString("ImportedItemFailedOnExport", serializationInfo.GetString("FailureMessage"));
				objectManager.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, loggerObject, message);
				continue;
			}
			if (infoHelper.Contains("ParentId") && !serializationInfoHelper.Contains("ParentId"))
			{
				serializationInfo.AddValue("ParentId", infoHelper.Info.GetString("ParentId"));
			}
			sPFile = CreateOrUpdateFile(fileOrListItem, loggerObject, web, id, ref fileUrl, fileExistsInDb, isFirstVersion, infoHelper.Contains("WebParts"), serializationInfoHelper, (listItemVersionInfo != null) ? listItemVersionInfo : serializationInfoHelper, context);
			if (sPFile == null)
			{
				break;
			}
			if (serializationInfoHelper.Contains("WebParts") && !settings.IgnoreWebParts)
			{
				string text2 = serializationInfo.GetString("WebParts");
				if (!string.IsNullOrEmpty(text2))
				{
					UpdateWebPartData(web, sPFile, loggerObject, text2, context, selector, (fileUrl == null) ? sPFile.ServerRelativeUrl : fileUrl, id, empty, originalParentWebUrl);
				}
			}
			fileExistsInDb = true;
		}
		if (!flag)
		{
			string message2 = string.Format(CultureInfo.InvariantCulture, "Warning: Cannot import version {0} in the current package.", new object[1] { version });
			objectManager.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, loggerObject, message2);
			return null;
		}
		return sPFile;
	}

	private static SerializationInfoHelper GetListItemVersionInfo(string version, SerializationInfoHelper infoHelperListitem)
	{
		SerializationInfoHelper result = null;
		if (infoHelperListitem != null)
		{
			string s = infoHelperListitem.Info.GetString("Versions");
			XmlDocument xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(s)))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			foreach (XmlNode childNode in xmlDocument.DocumentElement.ChildNodes)
			{
				XmlElement xmlElement = (XmlElement)childNode;
				SerializationInfo serializationInfo = new SerializationInfo(typeof(XmlElement), new FormatterConverter());
				foreach (XmlAttribute attribute2 in xmlElement.Attributes)
				{
					serializationInfo.AddValue(attribute2.Name, attribute2.Value);
				}
				string attribute = xmlElement.GetAttribute("Version");
				if (string.Compare(attribute, version, StringComparison.OrdinalIgnoreCase) == 0)
				{
					result = new SerializationInfoHelper(serializationInfo);
					break;
				}
			}
		}
		return result;
	}

	private static void UpdateLinks(SPFile file, SPLoggerObject loggerObject, string linksXml, StreamingContext context, ISurrogateSelector selector)
	{
		ImportStreamingContext importStreamingContext = context.Context as ImportStreamingContext;
		if (linksXml != null && file != null)
		{
			XmlDocument xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(linksXml)))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			LinkSerializer linkSerializer = new LinkSerializer();
			SerializationInfo serializationInfo = new SerializationInfo(typeof(SPLinkCollection), new FormatterConverter());
			serializationInfo.AddValue("Links", xmlDocument);
			serializationInfo.AddValue("SPLoggerObject", loggerObject);
			importStreamingContext.Settings.Logger.Log(DeploymentLogSeverity.Progress, loggerObject, string.Format(CultureInfo.InvariantCulture, "{0} {1}", new object[2]
			{
				SPResource.GetString("Importing"),
				SPResource.GetString("ListItemTypeLinks")
			}));
			linkSerializer.SetObjectData(file, serializationInfo, context, selector);
			loggerObject.Indention--;
		}
	}

	protected override void GetDataFromDataSet(object obj, SerializationInfo info, StreamingContext context)
	{
		ExportObject exportObject = obj as ExportObject;
		InitializeExport(info, context.Context as ExportStreamingContext);
		InitializeLoggerObject(SPDeploymentObjectType.File, exportObject);
		ExportDataFileManager exportFileManager = base.ExportContext.ExportFileManager;
		int index = 0;
		DataRow dataRow = exportObject.DataSet.Tables[index].Rows[exportObject.DataSetRow];
		SPWeb web = base.ExportObjectManager.GetWeb(exportObject.ParentWebId);
		if (web == null || !SecurityCheck.OnFileExport(base.ExportContext, dataRow.ItemArray[25]))
		{
			exportObject.IgnoreForExport = true;
			return;
		}
		if (26 < dataRow.ItemArray.Length && (int)dataRow.ItemArray[26] != 0)
		{
			exportObject.IgnoreForExport = true;
			return;
		}
		int num = (int)dataRow.ItemArray[11];
		int size = 0;
		if (!dataRow.IsNull(24))
		{
			size = (int)dataRow.ItemArray[24];
		}
		byte b = (byte)dataRow.ItemArray[22];
		object obj2 = dataRow.ItemArray[16];
		string text = string.Empty;
		string setupPathUser = string.Empty;
		byte setupPathVersion = 0;
		if (obj2 != null)
		{
			text = obj2.ToString();
		}
		if (num == 1 && string.IsNullOrEmpty(text) && dataRow.ItemArray[7] != DBNull.Value)
		{
			exportObject.IgnoreForExport = true;
			return;
		}
		base.ExportSettings.Logger.Log(DeploymentLogSeverity.Progress, base.LoggerObject, SPResource.GetString("FileImportExport", SPResource.GetString("Exporting"), exportObject.Url));
		if (IsAttachment(dataRow.ItemArray[14].ToString()))
		{
			base.ExportSettings.Logger.Log(DeploymentLogSeverity.None, base.LoggerObject, SPResource.GetString("ListItemExportsAttachment"));
			exportObject.IgnoreForExport = true;
			return;
		}
		if (!dataRow.IsNull(17))
		{
			setupPathUser = dataRow.ItemArray[17].ToString();
		}
		if (!dataRow.IsNull(18))
		{
			setupPathVersion = (byte)dataRow.ItemArray[18];
		}
		string url = exportObject.Url;
		Guid empty = Guid.Empty;
		string text2 = SPUtility.ConvertToServiceRelUrl(url, web.ServerRelativeUrl);
		info.AddValue("Url", text2);
		info.AddValue("Id", exportObject.Id);
		info.AddValue("ParentWebId", web.ID);
		info.AddValue("ParentWebUrl", web.ServerRelativeUrl);
		info.AddValue("Name", dataRow.ItemArray[15]);
		info.AddValue("ListItemIntId", dataRow.ItemArray[7]);
		if (!(dataRow.ItemArray[4] is DBNull))
		{
			empty = new Guid(dataRow.ItemArray[4].ToString());
			info.AddValue("ListId", empty);
		}
		info.AddValue("ParentId", dataRow.ItemArray[5]);
		info.AddValue("TimeCreated", dataRow.ItemArray[12]);
		info.AddValue("TimeLastModified", dataRow.ItemArray[13]);
		string value = dataRow.ItemArray[10].ToString();
		info.AddValue("Version", value);
		info.AddValue("CheckinComment", dataRow.ItemArray[19]);
		DataRow[] childRows = dataRow.GetChildRows("FileVersionRelation");
		DataRow[] childRows2 = dataRow.GetChildRows("FileDocsRelation");
		int num2 = childRows.Length + childRows2.Length;
		bool containsMinor = false;
		if ((base.ExportSettings.IncludeVersions == SPIncludeVersions.CurrentVersion && childRows2.Length == 1) || base.ExportSettings.IncludeVersions == SPIncludeVersions.LastMajor || num2 == 1)
		{
			int num3 = (int)dataRow.ItemArray[9];
			if (base.ExportSettings.IncludeVersions == SPIncludeVersions.LastMajorAndMinor && num3 % SPFile.MAX_MINORVERSION != 0 && num3 > SPFile.MAX_MINORVERSION)
			{
				base.ExportSettings.Logger.Log(DeploymentLogSeverity.Warning, base.LoggerObject, SPResource.GetString("ExportMinorWitnNoMajor"));
			}
			SaveFile(info, exportFileManager, web, num == 1, text, setupPathUser, setupPathVersion, text2, size, b);
			if (b == 2)
			{
				containsMinor = true;
			}
			HandleMetaInfo(base.ExportObjectManager, web, dataRow.ItemArray[8], info);
		}
		else
		{
			GetFileVersionsFromDataSet(dataRow, base.ExportSettings, info, out containsMinor);
		}
		GetWebPartDataFromDataSet(dataRow, base.ExportSettings, bUseWebPartVersion: false, info, containsMinor);
		GetPersonalizationsDataFromDataSet(dataRow, info);
		GetLinksFromDataSet(dataRow, base.ExportSettings, info, containsMinor);
		GetDocVersionEventsFromDataSet(web, dataRow, base.ExportSettings, info, containsMinor);
	}

	private static bool IsAttachment(string dirName)
	{
		if (string.IsNullOrEmpty(dirName) || dirName.Length < "Attachments".Length + 2 || dirName.IndexOf("Attachments", StringComparison.OrdinalIgnoreCase) <= 0)
		{
			return false;
		}
		int num = dirName.LastIndexOf("/", StringComparison.OrdinalIgnoreCase);
		if (num <= 0)
		{
			return false;
		}
		string s = dirName.Substring(num + 1);
		dirName = dirName.Substring(0, num);
		if (!int.TryParse(s, NumberStyles.None, CultureInfo.InvariantCulture, out var _))
		{
			return false;
		}
		num = dirName.LastIndexOf("/", StringComparison.OrdinalIgnoreCase);
		if (num <= 0)
		{
			return false;
		}
		string text = dirName.Substring(num + 1);
		dirName = dirName.Substring(0, num);
		return text.Equals("Attachments");
	}

	internal static void GetWebPartDataFromDataSet(DataRow fileMetaData, SPExportSettings settings, bool bUseWebPartVersion, SerializationInfo info, bool containsMinor)
	{
		ArrayList arrayList = null;
		DataRow[] array = ((!bUseWebPartVersion) ? fileMetaData.GetChildRows("WebPartRelation") : fileMetaData.GetChildRows("WebPartVersionRelation"));
		if (array.Length <= 0)
		{
			return;
		}
		arrayList = new ArrayList();
		DataRow[] array2 = array;
		foreach (DataRow dataRow in array2)
		{
			byte b = (byte)dataRow.ItemArray[18];
			if (b != 1 || !containsMinor || settings.IncludeVersions != SPIncludeVersions.CurrentVersion)
			{
				arrayList.Add(dataRow);
			}
		}
		if (arrayList.Count > 0)
		{
			info.AddValue("WebParts", arrayList, typeof(DeploymentWebPartCollection));
		}
	}

	private static void GetPersonalizationsDataFromDataSet(DataRow fileMetaData, SerializationInfo info)
	{
		DataRow[] childRows = fileMetaData.GetChildRows("PersonalizationsRelation");
		if (childRows.Length > 0)
		{
			ArrayList arrayList = new ArrayList();
			DataRow[] array = childRows;
			foreach (DataRow value in array)
			{
				arrayList.Add(value);
			}
			if (arrayList.Count > 0)
			{
				info.AddValue("Personalizations", arrayList, typeof(SPPersonalizationCollection));
			}
		}
	}

	private static void GetLinksFromDataSet(DataRow fileMetaData, SPExportSettings settings, SerializationInfo info, bool containsMinor)
	{
		DataRow[] childRows = fileMetaData.GetChildRows("FileLinksRelation");
		ArrayList arrayList = null;
		if (childRows.Length <= 0)
		{
			return;
		}
		arrayList = new ArrayList();
		DataRow[] array = childRows;
		foreach (DataRow dataRow in array)
		{
			if (containsMinor && settings.IncludeVersions == SPIncludeVersions.CurrentVersion && !dataRow.IsNull(9))
			{
				byte b = (byte)dataRow.ItemArray[9];
				if (b == 1)
				{
					continue;
				}
			}
			arrayList.Add(dataRow);
		}
		if (arrayList.Count > 0)
		{
			info.AddValue("Links", arrayList, typeof(SPLinkCollection));
		}
	}

	private static void GetDocVersionEventsFromDataSet(SPWeb parentWeb, DataRow fileData, SPExportSettings settings, SerializationInfo info, bool containsMinor)
	{
		if (parentWeb != null && !parentWeb.Site.ContentDatabase.SupportsDocVersionEventsImportExport)
		{
			ULS.SendTraceTag(6149975u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Current database has not yet been upgraded to a version supporting version events.");
			return;
		}
		DataRow[] childRows = fileData.GetChildRows("FileVersionEventsRelation");
		if (childRows == null || childRows.Length <= 0)
		{
			return;
		}
		ArrayList arrayList = new ArrayList();
		DataRow[] array = childRows;
		foreach (DataRow dataRow in array)
		{
			if (containsMinor && settings.IncludeVersions == SPIncludeVersions.CurrentVersion && !dataRow.IsNull(6))
			{
				byte b = (byte)dataRow.ItemArray[6];
				if (b == 1)
				{
					continue;
				}
			}
			arrayList.Add(dataRow);
		}
		if (arrayList.Count > 0)
		{
			info.AddValue("VersionEvents", arrayList, typeof(SPFileVersionEventCollection));
		}
	}

	private SPWeb GetParentWeb(SerializationInfoHelper infoHelper)
	{
		SerializationInfo info = infoHelper.Info;
		Guid parentWebId = new Guid(info.GetString("ParentWebId"));
		Guid fileId = new Guid(info.GetString("Id"));
		string fileUrl = info.GetString("Url");
		string parentWebUrl = null;
		if (infoHelper.Contains("ParentWebUrl"))
		{
			parentWebUrl = info.GetString("ParentWebUrl");
		}
		Guid parentId = new Guid(info.GetString("ParentId"));
		Guid listId = Guid.Empty;
		if (infoHelper.Contains("ListId"))
		{
			listId = new Guid(infoHelper.Info.GetString("ListId"));
		}
		return GetParentWeb(parentWebId, fileId, fileUrl, parentId, parentWebUrl, listId);
	}

	private SPWeb GetParentWeb(Guid parentWebId, Guid fileId, string fileUrl, Guid parentId, string parentWebUrl, Guid listId)
	{
		SPWeb sPWeb = null;
		string text = null;
		if (!base.ImportObjectManager.IsSystemObject(parentWebId, SPObjectType.Web) && base.ImportSettings.RetainObjectIdentity)
		{
			sPWeb = base.ImportObjectManager.GetWeb(base.ImportObjectManager.GetTargetId(parentWebId));
		}
		else
		{
			text = GetParentUrl(fileId, parentId, listId, base.ImportObjectManager);
			if (text != null)
			{
				sPWeb = base.ImportObjectManager.GetParentWeb(text, typeof(SPFolder));
			}
			if (text == null || sPWeb == null)
			{
				sPWeb = base.ImportObjectManager.GetWeb(base.ImportObjectManager.GetTargetId(parentWebId));
				if (sPWeb == null && parentWebUrl != null)
				{
					text = base.ImportObjectManager.ConvertToDestinationServerRelativeUrl(parentWebUrl);
					sPWeb = base.ImportObjectManager.GetWeb(text);
				}
			}
		}
		if (sPWeb == null)
		{
			string text2 = SPResource.GetString("FileObject");
			if (text == null)
			{
				text = base.ImportObjectManager.ConvertToDestinationServerRelativeUrl(parentWebUrl);
			}
			SPException ex = new SPException(SPResource.GetString("ParentWebNotFound", text2, fileUrl, text));
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, ex, throwNewException: false);
			throw ex;
		}
		return sPWeb;
	}

	internal static string GetParentUrl(Guid fileId, Guid parentId, Guid listId, ImportObjectManager importObjectManager)
	{
		return GetParentUrl(fileId, Guid.Empty, parentId, listId, importObjectManager);
	}

	internal static string GetParentUrl(Guid fileId, Guid listItemGuid, Guid parentId, Guid listId, ImportObjectManager importObjectManager)
	{
		string text = null;
		text = importObjectManager.GetTargetParentUrl(fileId, parentId);
		if (text == null)
		{
			text = importObjectManager.GetTargetParentUrl(listItemGuid, parentId);
		}
		if (text == null && listId != Guid.Empty)
		{
			text = importObjectManager.GetTargetParentUrl(listId, Guid.Empty);
			if (text == null)
			{
				foreach (KeyValuePair<Guid, SPImportObject> item in importObjectManager.RootObjectMap)
				{
					SPImportObject value = item.Value;
					if (value.Type == SPDeploymentObjectType.ListItem && value.ParentId == listId)
					{
						text = value.TargetParentUrl;
						if (!importObjectManager.SourceIdToDestUrlMap.ContainsKey(listId))
						{
							importObjectManager.MapObjectUrl(listId, text);
						}
						break;
					}
				}
			}
		}
		return text;
	}

	private SPFile GetFile(SPWeb parentWeb, out bool isDeleted, out bool fileExistsInDb, out string destFileUrl)
	{
		SerializationInfo info = base.InfoHelper.Info;
		string fileUrl = info.GetString("Url");
		Guid fileId = new Guid(info.GetString("Id"));
		Guid parentId = new Guid(info.GetString("ParentId"));
		Guid listId = Guid.Empty;
		if (base.InfoHelper.Contains("ListId"))
		{
			listId = new Guid(base.InfoHelper.Info.GetString("ListId"));
		}
		return GetFile(parentWeb, fileId, fileUrl, parentId, listId, out isDeleted, out fileExistsInDb, out destFileUrl);
	}

	private SPFile GetFile(SPWeb parentWeb, Guid fileId, string fileUrl, Guid parentId, Guid listId, out bool isDeleted, out bool fileExistsInDb, out string destFileUrl)
	{
		SPFile sPFile = null;
		if (string.IsNullOrEmpty(fileUrl) && parentWeb.IsRootWeb)
		{
			throw new ArgumentNullException("fileUrl");
		}
		fileExistsInDb = false;
		isDeleted = false;
		Guid destFileId = Guid.Empty;
		destFileUrl = GetFileUrl(parentWeb, fileId, Guid.Empty, fileUrl, parentId, listId, base.ImportObjectManager);
		if (!IsSystemFile(fileId) && base.ImportSettings.RetainObjectIdentity)
		{
			fileExistsInDb = FindFileInDatabase(parentWeb, fileId, null, deleteRecycleBinItems: true, out isDeleted, out destFileId);
			if (fileExistsInDb)
			{
				sPFile = new SPFile(parentWeb, destFileId);
				destFileUrl = sPFile.ServerRelativeUrl;
			}
			else
			{
				sPFile = new SPFile(parentWeb, fileId);
			}
		}
		else
		{
			sPFile = new SPFile(parentWeb, parentWeb.GetWebRelativeUrlFromUrl(destFileUrl));
			fileExistsInDb = FindFileInDatabase(parentWeb, Guid.Empty, destFileUrl, deleteRecycleBinItems: false, out isDeleted, out destFileId);
		}
		if (fileExistsInDb)
		{
			if (destFileId != fileId)
			{
				base.ImportObjectManager.MapObjectId(fileId, destFileId);
			}
		}
		else if (!base.ImportSettings.RetainObjectIdentity)
		{
			base.ImportObjectManager.MapObjectId(fileId, Guid.NewGuid());
		}
		return sPFile;
	}

	private bool IsSystemFile(Guid fileId)
	{
		return IsSystemFile(base.ImportObjectManager, fileId);
	}

	internal static bool IsSystemFile(ImportObjectManager objectManager, Guid fileId)
	{
		if (!objectManager.IsSystemObject(fileId, SPObjectType.File))
		{
			return objectManager.IsSystemObject(fileId, SPObjectType.DocLibFile);
		}
		return true;
	}

	private bool FindFileInDatabase(SPWeb parentWeb, Guid fileId, string destFileUrl, bool deleteRecycleBinItems, out bool isDeleted, out Guid destFileId)
	{
		SqlSession readOnlySqlSession = base.ImportObjectManager.ReadOnlySqlSession;
		if (!string.IsNullOrEmpty(destFileUrl))
		{
			if (!destFileUrl.StartsWith("/", StringComparison.OrdinalIgnoreCase))
			{
				destFileUrl = base.ImportObjectManager.CombineUrl(parentWeb.ServerRelativeUrl, destFileUrl);
			}
			destFileUrl = SPUtility.ConvertToServiceRelUrl(destFileUrl, "/");
		}
		bool flag = false;
		using SqlCommand sqlCommand = GetCommandToSearchFile();
		sqlCommand.Parameters["@SiteId"].Value = parentWeb.Site.ID;
		sqlCommand.Parameters["@WebId"].Value = parentWeb.ID;
		sqlCommand.Parameters["@DocId"].Value = ((fileId == Guid.Empty) ? DBNull.Value : ((object)fileId));
		sqlCommand.Parameters["@Url"].Value = ((destFileUrl == null) ? ((IConvertible)DBNull.Value) : ((IConvertible)destFileUrl));
		if (deleteRecycleBinItems)
		{
			sqlCommand.Parameters["DeleteRecycleBinItems"].Value = 1;
		}
		readOnlySqlSession.ExecuteNonQuery(sqlCommand);
		object value = sqlCommand.Parameters["@ReturnValue"].Value;
		int num = ((value != null) ? ((int)value) : 0);
		if (num == 80)
		{
			SPException ex = new SPException(SPResource.GetString("ImportGuidAlreadyExists"));
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, ex, throwNewException: false);
			throw ex;
		}
		isDeleted = (bool)sqlCommand.Parameters["@IsDeleted"].Value;
		destFileId = Guid.Empty;
		if (sqlCommand.Parameters["@DestDocId"].Value != DBNull.Value)
		{
			destFileId = (Guid)sqlCommand.Parameters["@DestDocId"].Value;
		}
		return (bool)sqlCommand.Parameters["@DocExists"].Value;
	}

	private static SqlCommand GetCommandToSearchFile()
	{
		SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.CommandText = "proc_FileExists ";
		sqlCommand.Parameters.Add(new SqlParameter("@SiteId", SqlDbType.UniqueIdentifier));
		sqlCommand.Parameters.Add(new SqlParameter("@WebId", SqlDbType.UniqueIdentifier));
		sqlCommand.Parameters.Add(new SqlParameter("@DocId", SqlDbType.UniqueIdentifier));
		sqlCommand.Parameters.Add(new SqlParameter("@Url", SqlDbType.NVarChar, 256));
		sqlCommand.Parameters.Add(new SqlParameter("DeleteRecycleBinItems", SqlDbType.Bit));
		sqlCommand.Parameters.Add(new SqlParameter("@IsDeleted", SqlDbType.Bit));
		sqlCommand.Parameters["@IsDeleted"].Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add(new SqlParameter("@DocExists", SqlDbType.Bit));
		sqlCommand.Parameters["@DocExists"].Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add(new SqlParameter("@DestDocId", SqlDbType.UniqueIdentifier));
		sqlCommand.Parameters["@DestDocId"].Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add(new SqlParameter("@ReturnValue", SqlDbType.Int));
		sqlCommand.Parameters["@ReturnValue"].Direction = ParameterDirection.ReturnValue;
		return sqlCommand;
	}

	internal static string GetFileUrl(SerializationInfoHelper infoHelper, SPWeb parentWeb, ImportObjectManager importObjectManager)
	{
		return GetFileUrl(infoHelper, Guid.Empty, parentWeb, importObjectManager);
	}

	internal static string GetFileUrl(SerializationInfoHelper infoHelper, Guid listItemGuid, SPWeb parentWeb, ImportObjectManager importObjectManager)
	{
		string fileUrl = infoHelper.Info.GetString("Url");
		Guid fileId = new Guid(infoHelper.Info.GetString("Id"));
		Guid parentId = new Guid(infoHelper.Info.GetString("ParentId"));
		Guid listId = Guid.Empty;
		if (infoHelper.Contains("ListId"))
		{
			listId = new Guid(infoHelper.Info.GetString("ListId"));
		}
		return GetFileUrl(parentWeb, fileId, listItemGuid, fileUrl, parentId, listId, importObjectManager);
	}

	internal static string GetFileUrl(SPWeb parentWeb, Guid fileId, Guid listItemGuid, string fileUrl, Guid parentId, Guid listId, ImportObjectManager importObjectManager)
	{
		string text = null;
		text = importObjectManager.GetTargetUrl(fileId);
		if (text == null)
		{
			string parentUrl = GetParentUrl(fileId, listItemGuid, parentId, listId, importObjectManager);
			text = ((parentUrl == null) ? importObjectManager.CombineUrl(parentWeb.ServerRelativeUrl, fileUrl) : (parentUrl + Path.GetFileName(fileUrl)));
			importObjectManager.MapObjectUrl(fileId, text);
		}
		return text;
	}

	private static void GetFileVersionsFromDataSet(DataRow fileMetaData, SPExportSettings settings, SerializationInfo info, out bool containsMinor)
	{
		containsMinor = false;
		DataRow[] childRows = fileMetaData.GetChildRows("FileVersionRelation");
		DataRow[] childRows2 = fileMetaData.GetChildRows("FileDocsRelation");
		int num = childRows.Length + childRows2.Length;
		if (num <= 1)
		{
			return;
		}
		ArrayList arrayList = new ArrayList(num);
		bool flag = false;
		int num2 = (int)fileMetaData.ItemArray[9];
		if (settings.IncludeVersions == SPIncludeVersions.All)
		{
			DataRow[] array = childRows;
			foreach (DataRow dataRow in array)
			{
				if (!flag && num2 < (int)dataRow.ItemArray[1])
				{
					arrayList.Add(childRows2[0]);
					flag = true;
				}
				arrayList.Add(dataRow);
			}
		}
		if (settings.IncludeVersions != SPIncludeVersions.CurrentVersion && !flag)
		{
			byte b = (byte)childRows2[0].ItemArray[7];
			if (b == 2)
			{
				containsMinor = true;
			}
			arrayList.Add(childRows2[0]);
		}
		if (childRows2.Length > 1)
		{
			byte b2 = (byte)childRows2[1].ItemArray[7];
			if (b2 == 2)
			{
				containsMinor = true;
			}
			arrayList.Add(childRows2[1]);
		}
		if (arrayList.Count > 0)
		{
			info.AddValue("Versions", arrayList, typeof(SPFileVersionCollection));
		}
	}

	internal static int GetVersionFromVersionString(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return 0;
		}
		string[] array = value.Split('.');
		if (array.Length != 2)
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, "value not #.#"));
		}
		int num = int.Parse(array[0], CultureInfo.InvariantCulture) * SPFile.MAX_MINORVERSION;
		int num2 = int.Parse(array[1], CultureInfo.InvariantCulture);
		return num + num2;
	}

	internal static void SplitPathAuthor(ref string setupPath, out string author)
	{
		string[] array = setupPath.Split('|');
		if (array.Length > 0)
		{
			setupPath = array[0];
		}
		if (array.Length > 1)
		{
			author = array[1];
		}
		else
		{
			author = string.Empty;
		}
	}

	internal static void AddUser(string username, string attributeName, ExportObjectManager objectManager, SerializationInfo info)
	{
		if (string.IsNullOrEmpty(username))
		{
			return;
		}
		if (int.TryParse(username, out var result))
		{
			info.AddValue(attributeName, result);
			return;
		}
		try
		{
			SPUser userByLogin = objectManager.GetUserByLogin(username);
			if (userByLogin != null)
			{
				info.AddValue(attributeName, userByLogin.ID);
			}
		}
		catch (SPException)
		{
		}
	}

	internal static void HandleMetaInfo(ExportObjectManager objectManager, SPWeb parentWeb, object metaInfoObject, SerializationInfo info)
	{
		MetaInfoHandler metaInfoHandler = null;
		if (metaInfoObject is DBNull)
		{
			return;
		}
		object unCompressListMetaInfoForExport = parentWeb.Request.GetUnCompressListMetaInfoForExport(parentWeb.Url, (byte[])metaInfoObject);
		metaInfoHandler = new MetaInfoHandler(unCompressListMetaInfoForExport);
		if (metaInfoHandler.Contains("vti_author"))
		{
			MetaInfoProperty metaInfoProperty = metaInfoHandler["vti_author"];
			if (metaInfoProperty != null)
			{
				string text = (string)metaInfoProperty.Value;
				if (text.IndexOf("\\\\", StringComparison.OrdinalIgnoreCase) >= 0)
				{
					text = text.Replace("\\\\", "\\");
				}
				AddUser(text, "Author", objectManager, info);
			}
		}
		if (metaInfoHandler.Contains("vti_modifiedby"))
		{
			MetaInfoProperty metaInfoProperty2 = metaInfoHandler["vti_modifiedby"];
			if (metaInfoProperty2 != null)
			{
				string text2 = (string)metaInfoProperty2.Value;
				if (text2.IndexOf("\\\\", StringComparison.OrdinalIgnoreCase) >= 0)
				{
					text2 = text2.Replace("\\\\", "\\");
				}
				AddUser(text2, "ModifiedBy", objectManager, info);
			}
		}
		metaInfoHandler.ScrubClean();
		Hashtable hashtable = metaInfoHandler.ToDictionary();
		if (hashtable != null && hashtable.Count > 0)
		{
			info.AddValue("Properties", hashtable, typeof(Hashtable));
		}
	}

	internal void SaveFile(SerializationInfo info, ExportDataFileManager fileManager, SPWeb parentWeb, bool isGhosted, string setupPath, string setupPathUser, byte setupPathVersion, string webRelativeFileUrl, int size, byte level)
	{
		Stream stream = null;
		try
		{
			if (isGhosted)
			{
				info.AddValue("IsGhosted", value: true);
			}
			if (!string.IsNullOrEmpty(setupPath))
			{
				SplitPathAuthor(ref setupPath, out var author);
				info.AddValue("SetupPath", setupPath);
				if (2 <= setupPathVersion && setupPathVersion <= 16)
				{
					info.AddValue("SetupPathVersion", setupPathVersion);
				}
				if (string.IsNullOrEmpty(setupPathUser))
				{
					setupPathUser = author;
				}
				AddUser(setupPathUser, "SetupPathUser", base.ExportObjectManager, info);
			}
			if (isGhosted && !base.ExportSettings.ExportFrontEndFileStreams)
			{
				return;
			}
			if (size > 0)
			{
				try
				{
					stream = SPFile.GetFileStream(parentWeb, webRelativeFileUrl, (SPFileLevel)level, OpenBinaryFlags.OpenBinaryFlags_Unprotected, null, out var _, out var _);
				}
				catch (Exception ex)
				{
					base.ExportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, ex, throwNewException: false);
					info.AddValue("FailureMessage", ex.Message);
					if (base.ExportSettings.HaltOnNonfatalError)
					{
						throw;
					}
					return;
				}
			}
			else
			{
				stream = new MemoryStream();
			}
			string value = fileManager.AddFile(stream);
			if (!string.IsNullOrEmpty(value))
			{
				info.AddValue("FileValue", value);
			}
		}
		finally
		{
			stream?.Close();
		}
	}

	protected override void DeleteObject(DeploymentObject deployObject)
	{
		SPFile sPFile = null;
		bool fileExistsInDb = false;
		bool isDeleted = false;
		base.ImportObjectManager.EnsureParentWebId(deployObject);
		if (deployObject.ParentWebId != Guid.Empty)
		{
			SPWeb parentWeb = GetParentWeb(deployObject.ParentWebId, deployObject.Id, deployObject.Url, deployObject.ParentId, deployObject.ParentWebUrl, Guid.Empty);
			string destFileUrl = null;
			string fileUrl = deployObject.Url;
			if (deployObject.ParentWebUrl != "/" && deployObject.Url.StartsWith(deployObject.ParentWebUrl, StringComparison.OrdinalIgnoreCase))
			{
				fileUrl = deployObject.Url.Substring(deployObject.ParentWebUrl.Length);
			}
			sPFile = GetFile(parentWeb, deployObject.Id, fileUrl, deployObject.ParentId, Guid.Empty, out isDeleted, out fileExistsInDb, out destFileUrl);
		}
		if (sPFile != null && fileExistsInDb && !isDeleted)
		{
			try
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, SPResource.GetString("DeletingItem"));
				sPFile.Delete();
				return;
			}
			catch (Exception ex)
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Warning, base.LoggerObject, ex.Message);
				if (base.ImportSettings.HaltOnNonfatalError)
				{
					throw;
				}
				return;
			}
		}
		base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, SPResource.GetString("CannotDeleteObject", SPResource.GetString("FileObject"), deployObject.Id.ToString()));
	}

	private static Guid GetListId(SerializationInfoHelper infoHelper, SPWeb parentWeb, ImportObjectManager objectManager)
	{
		Guid empty = Guid.Empty;
		Guid guid = Guid.Empty;
		if (infoHelper.Contains("ListId"))
		{
			guid = objectManager.GetTargetId(new Guid(infoHelper.Info.GetString("ListId")));
		}
		if (!objectManager.IsSystemObject(guid, SPObjectType.List) && objectManager.ImportSettings.RetainObjectIdentity)
		{
			return guid;
		}
		Guid objectId = new Guid(infoHelper.Info.GetString("Id"));
		string dirName = objectManager.GetTargetParentUrl(objectId, guid);
		if (dirName == null)
		{
			string fileUrl = GetFileUrl(infoHelper, parentWeb, objectManager);
			Utility.SplitUrl(fileUrl, out dirName, out var _);
		}
		if (dirName != null)
		{
			if (!dirName.StartsWith("/", StringComparison.OrdinalIgnoreCase))
			{
				dirName = "/" + dirName;
			}
			string strUrl = SPUtility.ConvertToServiceRelUrl(dirName, parentWeb.ServerRelativeUrl);
			SPFolder folder = parentWeb.GetFolder(strUrl);
			empty = folder.ContainingDocumentLibrary;
			if (empty == Guid.Empty)
			{
				empty = folder.ParentListId;
			}
		}
		else
		{
			empty = objectManager.GetTargetId(guid);
		}
		return empty;
	}

	private static string RenameFileIfNeeded(SPFile file, SPLoggerObject loggerObject, string fileUrl, SPWeb parentWeb, SerializationInfoHelper infoHelper, ImportObjectManager importObjectManager)
	{
		bool flag = false;
		string text = fileUrl;
		string text2 = null;
		string text3 = null;
		if (file == null)
		{
			return text;
		}
		text3 = ((!infoHelper.Contains("WebRelativeFileUrl")) ? infoHelper.Info.GetString("Url") : infoHelper.Info.GetString("WebRelativeFileUrl"));
		Utility.SplitUrl(text3, out var dirName, out var leafName);
		string fullOrRelativeUri = SPUtility.ConvertToServiceRelUrl(text, parentWeb.ServerRelativeUrl);
		Utility.SplitUrl(fullOrRelativeUri, out var dirName2, out var leafName2);
		if (importObjectManager.ImportSettings.RetainObjectIdentity && string.Compare(dirName, dirName2, StringComparison.OrdinalIgnoreCase) != 0)
		{
			dirName2 = dirName;
			text2 = dirName2 + '/' + leafName2;
			flag = true;
		}
		if (string.Compare(leafName, leafName2, StringComparison.OrdinalIgnoreCase) != 0)
		{
			text2 = dirName2 + '/' + leafName;
			flag = true;
		}
		if (flag)
		{
			text = ((text2.StartsWith("/", StringComparison.OrdinalIgnoreCase) || !(parentWeb.ServerRelativeUrl != "/")) ? (parentWeb.ServerRelativeUrl + text2) : (parentWeb.ServerRelativeUrl + "/" + text2));
			bool disableAfterEvents = false;
			try
			{
				disableAfterEvents = parentWeb.Request.SetDisableAfterEvents(importObjectManager.ImportSettings.SuppressAfterEvents);
				importObjectManager.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, loggerObject, SPResource.GetString("MovingObject", file.ServerRelativeUrl, text));
				file.MoveTo(text);
			}
			catch (UnauthorizedAccessException innerEx)
			{
				SPException ex = new SPException(SPResource.GetString("AccessDenied"), innerEx);
				importObjectManager.ImportSettings.Logger.Log(DeploymentLogSeverity.Warning, loggerObject, ex, throwNewException: false);
				if (importObjectManager.ImportSettings.HaltOnWarning)
				{
					throw ex;
				}
			}
			catch (Exception exception)
			{
				importObjectManager.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, loggerObject, exception, throwNewException: false);
				if (importObjectManager.ImportSettings.HaltOnNonfatalError)
				{
					throw;
				}
			}
			finally
			{
				parentWeb.Request.SetDisableAfterEvents(disableAfterEvents);
			}
		}
		return text;
	}
}
