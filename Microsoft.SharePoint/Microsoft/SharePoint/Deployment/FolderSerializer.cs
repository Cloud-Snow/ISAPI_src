using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Deployment;

internal class FolderSerializer : DeploymentSerializationSurrogate
{
	public override object SetObjectData(object obj, SerializationInfo info, StreamingContext context, ISurrogateSelector selector)
	{
		InitializeImport(info, context.Context as ImportStreamingContext);
		if (HandleDelete(obj as DeploymentObject))
		{
			return null;
		}
		new Guid(info.GetString("Id"));
		string text = info.GetString("Url");
		InitializeLoggerObject(SPDeploymentObjectType.Folder, "Url");
		bool flag = false;
		bool flag2 = false;
		SPWeb sPWeb = null;
		SPFolder sPFolder = null;
		sPWeb = GetParentWeb(base.InfoHelper);
		base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, SPResource.GetString("ImportingFromUrl", text));
		sPFolder = GetFolder(sPWeb);
		if (!SecurityCheck.OnFolderImport(base.ImportContext, sPWeb, sPFolder))
		{
			return null;
		}
		if (sPFolder == null)
		{
			try
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.ExtendedVerbose, base.LoggerObject, SPResource.GetString("ImportCreatingObject"));
				sPFolder = CreateFolder(sPWeb);
				flag = true;
			}
			catch (UnauthorizedAccessException innerEx)
			{
				SPException ex = new SPException(SPResource.GetString("AccessDenied"), innerEx);
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Warning, base.LoggerObject, ex, throwNewException: false);
				if (base.ImportSettings.HaltOnWarning)
				{
					throw ex;
				}
				sPFolder = null;
			}
			catch (SPException ex2)
			{
				if (ex2.ErrorCode != -2130247139)
				{
					ImportStreamingContext importStreamingContext = context.Context as ImportStreamingContext;
					ImportObjectManager objectManager = importStreamingContext.ObjectManager;
					if (objectManager.SetRetryState(ex2.ErrorCode))
					{
						return null;
					}
					throw;
				}
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, SPResource.GetString("ParentFolderNotFound"));
				if (base.ImportSettings.HaltOnNonfatalError)
				{
					throw;
				}
			}
		}
		if (sPFolder == null)
		{
			return null;
		}
		if (!flag && base.ImportSettings.RetainObjectIdentity)
		{
			Guid listId = Guid.Empty;
			string folderUrl = info.GetString("Url");
			Guid folderParentId = new Guid(base.InfoHelper.Info.GetString("ParentFolderId"));
			if (base.InfoHelper.Contains("ContainingDocumentLibrary"))
			{
				listId = base.ImportObjectManager.GetTargetId(new Guid(base.InfoHelper.Info.GetString("ContainingDocumentLibrary")));
			}
			Guid guid = new Guid(info.GetString("Id"));
			string folderUrl2 = GetFolderUrl(guid, folderUrl, folderParentId, listId, sPWeb, base.ImportObjectManager, checkTargetUrl: false);
			if (!string.IsNullOrEmpty(sPFolder.Url) && !string.IsNullOrEmpty(folderUrl2) && folderUrl2 != sPFolder.Url)
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Progress, base.LoggerObject, SPResource.GetString("MovingObject", sPFolder.Url, folderUrl2));
				sPFolder.MoveTo(folderUrl2);
				sPWeb.Request.ClearListCache();
				sPFolder = sPWeb.GetFolder(folderUrl2);
				base.ImportObjectManager.MapObjectUrl(guid, sPFolder.ServerRelativeUrl);
			}
		}
		if (base.InfoHelper.Contains("WelcomePageUrl"))
		{
			try
			{
				sPFolder.WelcomePage = info.GetString("WelcomePageUrl");
				flag2 = true;
			}
			catch (Exception exception)
			{
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Warning, base.LoggerObject, exception, throwNewException: false);
				if (base.ImportSettings.HaltOnWarning)
				{
					throw;
				}
			}
		}
		bool useSecurityMappingDirectly = base.ImportObjectManager.ImportSettings.UseSecurityMappingDirectly;
		if (base.ImportObjectManager.ShouldImportAuthorEditorInfo())
		{
			bool preserveDeletedUserMetadataReferences = base.ImportObjectManager.ImportSettings.PreserveDeletedUserMetadataReferences;
			try
			{
				if (preserveDeletedUserMetadataReferences)
				{
					ImportObjectManager.ImportUser importUser = null;
					importUser = base.ImportObjectManager.GetImportUser(base.InfoHelper, sPWeb, "Author");
					if (importUser != null)
					{
						sPFolder.Properties["vti_author"] = importUser.Login;
						flag2 = true;
					}
				}
				else
				{
					SPUser user = base.ImportObjectManager.GetUser(base.InfoHelper, sPWeb, "Author");
					if (user != null)
					{
						sPFolder.Properties["vti_author"] = user.LoginName;
						flag2 = true;
					}
				}
			}
			catch (SPException ex3)
			{
				ULS.SendTraceTag(2885657u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Exception getting user for Author field for FolderSerializer. UseSecurityMappingDirectly = {0}. {1}", useSecurityMappingDirectly.ToString(), ex3.ToString());
				if (!useSecurityMappingDirectly)
				{
					throw;
				}
			}
			try
			{
				if (preserveDeletedUserMetadataReferences)
				{
					ImportObjectManager.ImportUser importUser2 = null;
					importUser2 = base.ImportObjectManager.GetImportUser(base.InfoHelper, sPWeb, "ModifiedBy");
					if (importUser2 != null)
					{
						sPFolder.Properties["vti_modifiedby"] = importUser2.Login;
						flag2 = true;
					}
				}
				else
				{
					SPUser user2 = base.ImportObjectManager.GetUser(base.InfoHelper, sPWeb, "ModifiedBy");
					if (user2 != null)
					{
						sPFolder.Properties["vti_modifiedby"] = user2.LoginName;
						flag2 = true;
					}
				}
			}
			catch (SPException ex4)
			{
				ULS.SendTraceTag(2885658u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Exception getting user for Editor field for FolderSerializer. UseSecurityMappingDirectly = {0}. {1}", useSecurityMappingDirectly.ToString(), ex4.ToString());
				if (!useSecurityMappingDirectly)
				{
					throw;
				}
			}
			if (base.InfoHelper.Contains("TimeLastModified"))
			{
				sPFolder.Properties["vti_timelastmodified"] = base.InfoHelper.Info.GetDateTime("TimeLastModified");
				flag2 = true;
			}
			if (base.InfoHelper.Contains("TimeCreated"))
			{
				sPFolder.Properties["vti_timecreated"] = base.InfoHelper.Info.GetDateTime("TimeCreated");
				flag2 = true;
			}
		}
		if (base.InfoHelper.Contains("Properties"))
		{
			ArrayList arrayList = (ArrayList)info.GetValue("Properties", typeof(ArrayList));
			if (arrayList != null)
			{
				Hashtable properties = sPFolder.Properties;
				foreach (object item in arrayList)
				{
					DictionarySerializer dictionarySerializer = new DictionarySerializer();
					DictionaryEntry dictionaryEntry = (DictionaryEntry)dictionarySerializer.SetObjectData(null, (SerializationInfo)item, context, selector);
					if ((string)dictionaryEntry.Key == "SourceThemeUrl")
					{
						string text2 = dictionaryEntry.Value as string;
						if (!string.IsNullOrEmpty(text2))
						{
							dictionaryEntry.Value = base.ImportObjectManager.ConvertToDestinationServerRelativeUrl(text2);
						}
					}
					if ((string)dictionaryEntry.Key == "vti_author" || (string)dictionaryEntry.Key == "vti_modifiedby")
					{
						continue;
					}
					if (properties.ContainsKey(dictionaryEntry.Key))
					{
						if (!(properties[dictionaryEntry.Key].GetType() == typeof(int)) || ((MetaInfoProperty)dictionaryEntry.Value).Type != MetaInfoValueType.String)
						{
							properties[dictionaryEntry.Key] = ((MetaInfoProperty)dictionaryEntry.Value).Value;
							continue;
						}
						ULS.SendTraceTag(2115341u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Skipped setting property {0} with value {1} as the type in source is {2} and the type in target is {3}", dictionaryEntry.Key, ((MetaInfoProperty)dictionaryEntry.Value).Value, ((MetaInfoProperty)dictionaryEntry.Value).Type, properties[dictionaryEntry.Key].GetType());
					}
					else
					{
						properties.Add(dictionaryEntry.Key, ((MetaInfoProperty)dictionaryEntry.Value).Value);
					}
				}
				flag2 = true;
			}
		}
		if (flag2)
		{
			sPFolder.UpdateOnImport();
		}
		return sPFolder;
	}

	protected override void GetDataFromDataSet(object obj, SerializationInfo info, StreamingContext context)
	{
		InitializeExport(info, context.Context as ExportStreamingContext);
		ExportObject exportObject = obj as ExportObject;
		DataRow dataRow = exportObject.DataSet.Tables[0].Rows[exportObject.DataSetRow];
		if (!SecurityCheck.OnFolderExport(base.ExportContext, dataRow.ItemArray[10]))
		{
			exportObject.IgnoreForExport = true;
			return;
		}
		SPWeb web = base.ExportObjectManager.GetWeb(exportObject.ParentWebId);
		if (web == null)
		{
			base.ExportObjectManager.IgnoredWebsMap[exportObject.ParentWebId] = true;
			exportObject.IgnoreForExport = true;
			return;
		}
		base.LoggerObject = new SPLoggerObject(SPDeploymentObjectType.Folder.ToString(), SPUtility.GetUrlFileName(exportObject.Url));
		base.ExportSettings.Logger.Log(DeploymentLogSeverity.Progress, base.LoggerObject, SPResource.GetString("Exporting") + " " + exportObject.Url);
		SerializationInfoHelper infoHelper = base.InfoHelper;
		infoHelper.AddValue("Id", exportObject.Id);
		string url = exportObject.Url;
		string entryValue = SPUtility.ConvertToServiceRelUrl(url, web.ServerRelativeUrl);
		infoHelper.AddValue("Url", entryValue);
		infoHelper.AddValue("Name", 4, dataRow, nullable: false);
		infoHelper.AddValue("ParentFolderId", exportObject.ParentId.ToString());
		infoHelper.AddValue("ParentWebId", exportObject.ParentWebId.ToString());
		infoHelper.AddValue("ParentWebUrl", web.ServerRelativeUrl);
		infoHelper.AddValue("ContainingDocumentLibrary", 5, dataRow, nullable: true);
		if (!(dataRow.ItemArray[5] is DBNull))
		{
			infoHelper.AddValue("ListItemIntId", dataRow.ItemArray[6]);
		}
		infoHelper.AddValue("WelcomePageUrl", 7, dataRow, nullable: true);
		infoHelper.AddValue("WelcomePageParameters", 8, dataRow, nullable: true);
		infoHelper.AddValue("TimeCreated", 12, dataRow, nullable: true);
		infoHelper.AddValue("TimeLastModified", 13, dataRow, nullable: true);
		if (!(dataRow.ItemArray[15] is DBNull))
		{
			infoHelper.AddValue("SortBehavior", 15, dataRow, nullable: true);
		}
		Hashtable metaInfo = GetMetaInfo(dataRow[11], web, info, base.ExportObjectManager);
		if (metaInfo != null && metaInfo.Count > 0)
		{
			info.AddValue("Properties", metaInfo, typeof(Hashtable));
		}
	}

	internal static Hashtable GetMetaInfo(object metaInfoObject, SPWeb parentWeb, SerializationInfo info, ExportObjectManager objectManager)
	{
		MetaInfoHandler metaInfoHandler = null;
		Hashtable result = null;
		if (!(metaInfoObject is DBNull))
		{
			object unCompressListMetaInfoForExport = parentWeb.Request.GetUnCompressListMetaInfoForExport(parentWeb.Url, (byte[])metaInfoObject);
			metaInfoHandler = new MetaInfoHandler(unCompressListMetaInfoForExport);
			if (metaInfoHandler.Contains("vti_author"))
			{
				SPUser userFromMetaInfo = GetUserFromMetaInfo(metaInfoHandler["vti_author"], objectManager);
				if (userFromMetaInfo != null)
				{
					info.AddValue("Author", userFromMetaInfo.ID);
					objectManager.AddUserGroupLookup(userFromMetaInfo.ID, bIsGroup: false);
				}
			}
			if (metaInfoHandler.Contains("vti_modifiedby"))
			{
				SPUser userFromMetaInfo2 = GetUserFromMetaInfo(metaInfoHandler["vti_modifiedby"], objectManager);
				if (userFromMetaInfo2 != null)
				{
					info.AddValue("ModifiedBy", userFromMetaInfo2.ID);
					objectManager.AddUserGroupLookup(userFromMetaInfo2.ID, bIsGroup: false);
				}
			}
			metaInfoHandler.ScrubClean();
			result = metaInfoHandler.ToDictionary();
		}
		return result;
	}

	private static SPUser GetUserFromMetaInfo(MetaInfoProperty mip, ExportObjectManager objectManager)
	{
		SPUser result = null;
		if (mip != null)
		{
			string text = (string)mip.Value;
			if (text.IndexOf("\\\\", StringComparison.OrdinalIgnoreCase) >= 0)
			{
				text = text.Replace("\\\\", "\\");
			}
			try
			{
				result = objectManager.GetUserByLogin(text);
			}
			catch (SPException)
			{
			}
		}
		return result;
	}

	private SPWeb GetParentWeb(SerializationInfoHelper infoHelper)
	{
		SPWeb sPWeb = null;
		Guid guid = Guid.Empty;
		string text = null;
		SerializationInfo info = infoHelper.Info;
		Guid guid2 = new Guid(info.GetString("ParentWebId"));
		if (infoHelper.Contains("ContainingDocumentLibrary"))
		{
			guid = new Guid(infoHelper.Info.GetString("ContainingDocumentLibrary"));
		}
		string text2 = info.GetString("Url");
		if (base.ImportObjectManager.RootWebOnlyList.ContainsKey(guid) && base.ImportObjectManager.RootWebOnlyList[guid])
		{
			sPWeb = base.ImportObjectManager.Site.RootWeb;
			if (!base.ImportObjectManager.SourceIdToDestUrlMap.ContainsKey(sPWeb.ID))
			{
				base.ImportObjectManager.MapObjectUrl(sPWeb.ID, sPWeb.ServerRelativeUrl);
			}
		}
		else if (!base.ImportObjectManager.IsSystemObject(guid2, SPObjectType.Web) && base.ImportSettings.RetainObjectIdentity)
		{
			sPWeb = base.ImportObjectManager.GetWeb(base.ImportObjectManager.GetTargetId(guid2));
		}
		else
		{
			Guid folderId = new Guid(info.GetString("Id"));
			Guid folderParentId = new Guid(infoHelper.Info.GetString("ParentFolderId"));
			text = GetParentUrl(folderId, text2, folderParentId, guid, guid2, base.ImportObjectManager);
			if (text != null)
			{
				sPWeb = base.ImportObjectManager.GetParentWeb(text, typeof(SPFolder));
			}
			if (text == null || sPWeb == null)
			{
				sPWeb = base.ImportObjectManager.GetWeb(base.ImportObjectManager.GetTargetId(guid2));
				if (sPWeb == null && infoHelper.Contains("ParentWebUrl"))
				{
					string sourceUrl = info.GetString("ParentWebUrl");
					text = base.ImportObjectManager.ConvertToDestinationServerRelativeUrl(sourceUrl);
					sPWeb = base.ImportObjectManager.GetWeb(text);
				}
			}
			if (sPWeb != null)
			{
				base.ImportObjectManager.MapObjectId(guid2, sPWeb.ID);
			}
		}
		if (sPWeb == null)
		{
			string text3 = SPResource.GetString("FileObject");
			if (text == null)
			{
				text = base.ImportObjectManager.ConvertToDestinationServerRelativeUrl(info.GetString("ParentWebUrl"));
			}
			SPException ex = new SPException(SPResource.GetString("ParentWebNotFound", text3, text2, text));
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, ex, throwNewException: false);
			throw ex;
		}
		return sPWeb;
	}

	private static bool IsSystemFolder(ImportObjectManager objectManager, Guid folderId)
	{
		if (!objectManager.IsSystemObject(folderId, SPObjectType.Folder))
		{
			return objectManager.IsSystemObject(folderId, SPObjectType.DocLibFolder);
		}
		return true;
	}

	private SPFolder GetFolder(SPWeb parentWeb)
	{
		SPFolder sPFolder = null;
		SerializationInfo info = base.InfoHelper.Info;
		Guid folderId = new Guid(info.GetString("Id"));
		string text = info.GetString("Url");
		if (IsSystemFolder(base.ImportObjectManager, folderId))
		{
			sPFolder = parentWeb.GetFolder(text);
			sPFolder = (sPFolder.Exists ? sPFolder : null);
		}
		else if (base.ImportSettings.RetainObjectIdentity)
		{
			sPFolder = GetFolderFromDatabase(parentWeb, folderId, text, restoreRecycleBinItems: true);
		}
		else
		{
			Guid folderParentId = new Guid(base.InfoHelper.Info.GetString("ParentFolderId"));
			Guid listId = Guid.Empty;
			if (base.InfoHelper.Contains("ContainingDocumentLibrary"))
			{
				listId = new Guid(base.InfoHelper.Info.GetString("ContainingDocumentLibrary"));
			}
			string folderUrl = GetFolderUrl(folderId, text, folderParentId, listId, parentWeb, base.ImportObjectManager);
			sPFolder = parentWeb.GetFolder(folderUrl);
			sPFolder = (sPFolder.Exists ? sPFolder : null);
		}
		AddFolderToImportMaps(folderId, sPFolder);
		return sPFolder;
	}

	private void AddFolderToImportMaps(Guid folderId, SPFolder folder)
	{
		if (folder != null)
		{
			base.ImportObjectManager.MapObjectId(folderId, folder.UniqueId);
			base.ImportObjectManager.MapObjectUrl(folderId, folder.ServerRelativeUrl);
		}
	}

	internal static string GetFolderUrl(Guid folderId, string folderUrl, Guid folderParentId, Guid listId, SPWeb parentWeb, ImportObjectManager objectManager)
	{
		return GetFolderUrl(folderId, folderUrl, folderParentId, listId, parentWeb, objectManager, checkTargetUrl: true);
	}

	internal static string GetFolderUrl(Guid folderId, string folderUrl, Guid folderParentId, Guid listId, SPWeb parentWeb, ImportObjectManager objectManager, bool checkTargetUrl)
	{
		string text = null;
		if (checkTargetUrl)
		{
			text = objectManager.GetTargetUrl(folderId);
		}
		if (text == null)
		{
			string parentUrl = GetParentUrl(folderId, folderUrl, folderParentId, listId, parentWeb.ID, objectManager);
			if (parentUrl != null)
			{
				int num = folderUrl.IndexOf("Forms/", StringComparison.OrdinalIgnoreCase);
				string text2;
				if (num >= 0 && parentUrl.IndexOf("Forms/", StringComparison.OrdinalIgnoreCase) < 0)
				{
					text2 = folderUrl.Substring(num);
				}
				else
				{
					int num2 = folderUrl.IndexOf("Lists/", StringComparison.OrdinalIgnoreCase);
					text2 = ((num2 < 0 || parentUrl.IndexOf("Lists/", StringComparison.OrdinalIgnoreCase) >= 0) ? Path.GetFileName(folderUrl) : folderUrl.Substring(num2));
				}
				text = parentUrl + text2;
			}
			else
			{
				text = parentWeb.ServerRelativeUrl + folderUrl;
			}
			string webRelativeUrlFromUrl = parentWeb.GetWebRelativeUrlFromUrl(text);
			if (objectManager.RootWebOnlyList.ContainsKey(listId) && objectManager.RootWebOnlyList[listId])
			{
				try
				{
					text = objectManager.CombineUrl(objectManager.Site.RootWeb.ServerRelativeUrl, folderUrl);
					webRelativeUrlFromUrl = parentWeb.GetWebRelativeUrlFromUrl(text);
				}
				catch
				{
				}
				return webRelativeUrlFromUrl;
			}
			if (checkTargetUrl)
			{
				objectManager.MapObjectUrl(folderId, text);
			}
		}
		return parentWeb.GetWebRelativeUrlFromUrl(text);
	}

	private static string GetParentUrl(Guid folderId, string folderUrl, Guid folderParentId, Guid listId, Guid parentWebId, ImportObjectManager objectManager)
	{
		string text = null;
		Guid parentId = ((folderUrl.Length == 0) ? parentWebId : folderParentId);
		text = objectManager.GetTargetParentUrl(folderId, parentId);
		if (text == null && objectManager.RootWebOnlyList.ContainsKey(listId))
		{
			text = objectManager.GetTargetParentUrl(folderId, parentWebId);
		}
		else if (text != null && objectManager.RootWebOnlyList.ContainsKey(listId) && text.EndsWith("/Lists/", StringComparison.OrdinalIgnoreCase))
		{
			text = objectManager.CombineUrl(objectManager.GetTargetParentUrl(folderId, parentWebId), "/Lists/");
		}
		else if (text != null && objectManager.RootWebOnlyList.ContainsKey(listId) && text.EndsWith("/_catalogs/", StringComparison.OrdinalIgnoreCase))
		{
			text = objectManager.CombineUrl(objectManager.GetTargetParentUrl(folderId, parentWebId), "/_catalogs/");
		}
		if (text == null && listId != Guid.Empty)
		{
			text = objectManager.GetTargetParentUrl(listId, Guid.Empty);
			if (text == null)
			{
				foreach (KeyValuePair<Guid, SPImportObject> item in objectManager.RootObjectMap)
				{
					SPImportObject value = item.Value;
					if (value.Type == SPDeploymentObjectType.ListItem && value.ParentId == listId)
					{
						SPList listFromFolderUrl = objectManager.GetListFromFolderUrl(value.TargetParentUrl, null);
						if (listFromFolderUrl != null)
						{
							text = listFromFolderUrl.RootFolderUrl + "/";
						}
						break;
					}
				}
			}
		}
		return text;
	}

	private SPFolder GetFolderFromDatabase(SPWeb parentWeb, Guid folderId, string sourceFolderUrl, bool restoreRecycleBinItems)
	{
		SPFolder result = null;
		SqlSession readOnlySqlSession = base.ImportObjectManager.ReadOnlySqlSession;
		using (SqlCommand sqlCommand = GetCommandToFindFolderInDatabase())
		{
			sqlCommand.Parameters["@SiteId"].Value = parentWeb.Site.ID;
			sqlCommand.Parameters["@FolderId"].Value = folderId;
			if (restoreRecycleBinItems)
			{
				sqlCommand.Parameters["RestoreRecycleBinItems"].Value = 1;
			}
			using SqlDataReader sqlDataReader = readOnlySqlSession.ExecuteReader(sqlCommand);
			object value = sqlCommand.Parameters["@ReturnValue"].Value;
			switch ((value != null) ? ((int)value) : 0)
			{
			case 80:
			{
				SPException ex = new SPException(SPResource.GetString("ImportGuidAlreadyExists", sourceFolderUrl, folderId.ToString()));
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, ex, throwNewException: false);
				throw ex;
			}
			case 30001:
			{
				SPException ex2 = new SPException(SPResource.GetString("ImportGuidAlreadyExistsInRecycleBin", sourceFolderUrl));
				base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, ex2, throwNewException: false);
				throw ex2;
			}
			default:
				if (sqlDataReader.HasRows)
				{
					sqlDataReader.Read();
					Guid guid = sqlDataReader.GetGuid(0);
					string strUrl = sqlDataReader.GetString(1);
					if (guid != parentWeb.ID)
					{
						base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, new InvalidOperationException(), throwNewException: false);
						throw new InvalidOperationException();
					}
					string strUrl2 = SPUtility.ConvertToServiceRelUrl(strUrl, parentWeb.ServerRelativeUrl);
					result = parentWeb.GetFolder(strUrl2);
				}
				break;
			}
		}
		return result;
	}

	private static SqlCommand GetCommandToFindFolderInDatabase()
	{
		SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.CommandText = "proc_DeplGetFolderById ";
		sqlCommand.Parameters.Add(new SqlParameter("@SiteId", SqlDbType.UniqueIdentifier));
		sqlCommand.Parameters.Add(new SqlParameter("@FolderId", SqlDbType.UniqueIdentifier));
		sqlCommand.Parameters.Add(new SqlParameter("RestoreRecycleBinItems", SqlDbType.Bit));
		sqlCommand.Parameters.Add(new SqlParameter("@ReturnValue", SqlDbType.Int));
		sqlCommand.Parameters["@ReturnValue"].Direction = ParameterDirection.ReturnValue;
		return sqlCommand;
	}

	private SPFolder CreateFolder(SPWeb parentWeb)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = ((base.ImportSettings != null && base.ImportSettings.IsMigrationJob) ? new SPReliabilityMonitor("FolderSerializer_Create", TaggingUtilities.ReserveTag(6865988u), TaggingUtilities.ReserveTag(6865989u), TaggingUtilities.ReserveTag(6865990u), base.ImportSettings.JobId.ToString(), base.ImportSettings.SubscriptionId, null, null, SPLogType.Diagnostic) : null);
		SerializationInfoHelper infoHelper = base.InfoHelper;
		ImportObjectManager importObjectManager = base.ImportObjectManager;
		SPFolder sPFolder = null;
		SerializationInfo info = infoHelper.Info;
		Guid guid = Guid.Empty;
		string text = null;
		bool flag = false;
		string text2 = info.GetString("Url");
		Guid guid2 = new Guid(info.GetString("Id"));
		if (infoHelper.Contains("ContainingDocumentLibrary"))
		{
			guid = importObjectManager.GetTargetId(new Guid(infoHelper.Info.GetString("ContainingDocumentLibrary")));
		}
		Guid folderParentId = new Guid(infoHelper.Info.GetString("ParentFolderId"));
		text = (importObjectManager.ImportSettings.RetainObjectIdentity ? text2 : GetFolderUrl(guid2, text2, folderParentId, guid, parentWeb, importObjectManager));
		if (!ValidateFolderName(parentWeb, text, guid))
		{
			sPReliabilityMonitor?.ExpectedFailure(TaggingUtilities.ReserveTag(6865991u), "Invalid folder name");
			return null;
		}
		Guid guid3 = (importObjectManager.ImportSettings.RetainObjectIdentity ? guid2 : Guid.NewGuid());
		int num = text.LastIndexOf("/", StringComparison.OrdinalIgnoreCase);
		if (guid != Guid.Empty && num >= 0 && infoHelper.Contains("ListItemIntId"))
		{
			int @int = infoHelper.Info.GetInt32("ListItemIntId");
			SPList list = GetList(guid, guid2, text2, folderParentId, parentWeb, importObjectManager);
			if (list != null)
			{
				SPListItem sPListItem = list.GetItems(SPQuery.TrivialQuery).Add(importObjectManager.CombineUrl(parentWeb.ServerRelativeUrl, text.Substring(0, num)), SPFileSystemObjectType.Folder);
				string text3 = text.Substring(num + 1);
				if (!text3.EndsWith("_.000", StringComparison.OrdinalIgnoreCase))
				{
					if (sPListItem.Fields.GetField("Title", bThrowException: false) != null)
					{
						sPListItem["Title"] = text3;
					}
					sPListItem.Name = text3;
				}
				if (!IsDocLibRowIdTaken(importObjectManager, list, guid3, @int))
				{
					sPListItem.SetIDForMigration(@int);
				}
				if (infoHelper.Contains("SortBehavior"))
				{
					string value = infoHelper.Info.GetString("SortBehavior");
					if (Convert.ToInt32(value, CultureInfo.InvariantCulture) == 0)
					{
						sPListItem.SortType = SPFileSystemObjectType.File;
					}
				}
				try
				{
					bool bIsPublish = !sPListItem.ParentList.EnableModeration;
					sPListItem.MigrationAddOrUpdate(bAddNew: true, bIsPublish, guid3, bNoVersion: false, importObjectManager.ImportSettings.SuppressAfterEvents);
				}
				catch (Exception ex)
				{
					bool flag2 = ex is SPException ex2 && ex2.ErrorCode == -2130245363;
					base.ImportSettings.Logger.Log((!flag2) ? DeploymentLogSeverity.Error : DeploymentLogSeverity.Warning, base.LoggerObject, ex, throwNewException: false);
					if (sPReliabilityMonitor != null)
					{
						if (flag2)
						{
							sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6865992u), ex);
						}
						else
						{
							sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6865993u), ex);
						}
					}
					if (base.ImportSettings.HaltOnNonfatalError)
					{
						throw;
					}
					return null;
				}
			}
			else
			{
				try
				{
					parentWeb.Request.CreateFolderOnImport(parentWeb.Url, text, guid3, 0);
				}
				catch (SPException ex3)
				{
					if (ex3.ErrorCode != -2130245363)
					{
						sPReliabilityMonitor?.UnexpectedFailure(TaggingUtilities.ReserveTag(6865995u), ex3);
						throw;
					}
					sPReliabilityMonitor?.ExpectedFailure(TaggingUtilities.ReserveTag(6865994u), ex3);
					flag = true;
				}
			}
		}
		else
		{
			try
			{
				parentWeb.Request.CreateFolderOnImport(parentWeb.Url, text, guid3, 0);
			}
			catch (SPException ex4)
			{
				if (ex4.ErrorCode != -2130245363)
				{
					sPReliabilityMonitor?.UnexpectedFailure(TaggingUtilities.ReserveTag(6865997u), ex4);
					throw;
				}
				sPReliabilityMonitor?.ExpectedFailure(TaggingUtilities.ReserveTag(6865996u), ex4);
				flag = true;
			}
		}
		sPFolder = parentWeb.GetFolder(text);
		if (!importObjectManager.ImportSettings.RetainObjectIdentity || flag)
		{
			importObjectManager.MapObjectId(guid2, guid3);
		}
		importObjectManager.MapObjectUrl(guid2, sPFolder.ServerRelativeUrl);
		sPReliabilityMonitor?.Success();
		return sPFolder;
	}

	private bool ValidateFolderName(SPWeb parentWeb, string folderUrl, Guid listId)
	{
		bool result = true;
		int num = folderUrl.LastIndexOf("/", StringComparison.OrdinalIgnoreCase);
		string text = string.Empty;
		if (num > -1 && folderUrl.Length > num + 1)
		{
			text = folderUrl.Substring(num + 1);
		}
		if (text.StartsWith("_vti_", StringComparison.OrdinalIgnoreCase))
		{
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, SPResource.GetString("InvalidFileName", text));
			result = false;
		}
		if (base.ImportObjectManager.RootWebOnlyList.ContainsKey(listId) && base.ImportObjectManager.RootWebOnlyList[listId] && !parentWeb.IsRootWeb)
		{
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, SPResource.GetString("SkippingImport"));
			result = false;
		}
		return result;
	}

	private SPList GetList(Guid origListId, Guid origFolderId, string origFolderUrl, Guid folderParentId, SPWeb parentWeb, ImportObjectManager objectManager)
	{
		SPList sPList = null;
		if (!objectManager.IsSystemObject(origListId, SPObjectType.List) && objectManager.ImportSettings.RetainObjectIdentity)
		{
			sPList = objectManager.GetList(parentWeb, origListId);
		}
		else
		{
			string text = GetParentUrl(origFolderId, origFolderUrl, folderParentId, origListId, parentWeb.ID, objectManager);
			SPFolder sPFolder = null;
			Guid guid;
			if (text != null)
			{
				if (!text.StartsWith("/", StringComparison.OrdinalIgnoreCase))
				{
					text = "/" + text;
				}
				string strUrl = SPUtility.ConvertToServiceRelUrl(text, parentWeb.ServerRelativeUrl);
				sPFolder = parentWeb.GetFolder(strUrl);
				guid = sPFolder.ParentListId;
			}
			else
			{
				guid = objectManager.GetTargetId(origListId);
			}
			if (guid != Guid.Empty)
			{
				try
				{
					sPList = objectManager.GetListAndCacheIfMissing(parentWeb, objectManager.GetTargetId(guid));
				}
				catch (Exception)
				{
				}
			}
		}
		if (sPList != null)
		{
			sPList.Items.AvoidUserLookupForSelect = true;
		}
		return sPList;
	}

	private static bool IsDocLibRowIdTaken(ImportObjectManager objManager, SPList list, Guid folderId, int originalListItemId)
	{
		string listItemUrl = null;
		bool deleteRecycleBinItems = !objManager.IsSystemObject(folderId, SPObjectType.DocLibFolder) && !objManager.IsSystemObject(folderId, SPObjectType.Folder) && objManager.ImportSettings.RetainObjectIdentity;
		objManager.FindListItemAndReserveId(list.ID, folderId, list.ParentWeb.ID, originalListItemId, isListItem: false, deleteRecycleBinItems, ref listItemUrl, out var _, out var _, out var _, out var isIdTaken);
		return isIdTaken;
	}

	protected override void DeleteObject(DeploymentObject deployObject)
	{
		SPFolder sPFolder = null;
		base.ImportObjectManager.EnsureParentWebId(deployObject);
		if (deployObject.ParentWebId != Guid.Empty)
		{
			SPWeb parentWeb = GetParentWeb(deployObject);
			if (!IsSystemFolder(base.ImportObjectManager, deployObject.Id) && base.ImportSettings.RetainObjectIdentity)
			{
				sPFolder = parentWeb.GetFolder(deployObject.Id);
			}
			else
			{
				string folderUrl = GetFolderUrl(deployObject.Id, deployObject.Url, deployObject.ParentId, Guid.Empty, parentWeb, base.ImportObjectManager);
				sPFolder = parentWeb.GetFolder(folderUrl);
			}
		}
		if (sPFolder != null)
		{
			try
			{
				sPFolder = (sPFolder.Exists ? sPFolder : null);
			}
			catch (FileNotFoundException)
			{
				sPFolder = null;
			}
			if (sPFolder != null && !IsAttachmentFolder(sPFolder))
			{
				sPFolder.Delete();
				return;
			}
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Verbose, base.LoggerObject, SPResource.GetString("CannotDeleteObject", SPResource.GetString("FolderObject"), deployObject.Id.ToString()));
		}
	}

	private static bool IsAttachmentFolder(SPFolder folder)
	{
		bool pbIsAttachment = false;
		folder.ParentWeb.Request.IsAttachment(folder.ServerRelativeUrl, out pbIsAttachment);
		return pbIsAttachment;
	}

	private SPWeb GetParentWeb(DeploymentObject deployObject)
	{
		SPWeb sPWeb = null;
		string text = null;
		if (!base.ImportObjectManager.IsSystemObject(deployObject.ParentWebId, SPObjectType.Web) && base.ImportSettings.RetainObjectIdentity)
		{
			sPWeb = base.ImportObjectManager.GetWeb(base.ImportObjectManager.GetTargetId(deployObject.ParentWebId));
		}
		else
		{
			string parentUrl = GetParentUrl(deployObject.Id, deployObject.Url, deployObject.ParentId, Guid.Empty, deployObject.ParentWebId, base.ImportObjectManager);
			if (parentUrl != null)
			{
				sPWeb = base.ImportObjectManager.GetParentWeb(parentUrl, typeof(SPFolder));
			}
			else
			{
				text = base.ImportObjectManager.ConvertToDestinationServerRelativeUrl(deployObject.ParentWebUrl);
				sPWeb = base.ImportObjectManager.GetWeb(text);
			}
		}
		if (sPWeb == null)
		{
			string text2 = SPResource.GetString("FolderObject");
			if (text == null && base.ImportSettings.RetainObjectIdentity)
			{
				text = base.ImportObjectManager.ConvertToDestinationServerRelativeUrl(deployObject.ParentWebUrl);
			}
			SPException ex = new SPException(SPResource.GetString("ParentWebNotFound", text2, deployObject.Url, (text == null) ? string.Empty : text));
			base.ImportSettings.Logger.Log(DeploymentLogSeverity.Error, base.LoggerObject, ex, throwNewException: false);
			throw ex;
		}
		return sPWeb;
	}
}
