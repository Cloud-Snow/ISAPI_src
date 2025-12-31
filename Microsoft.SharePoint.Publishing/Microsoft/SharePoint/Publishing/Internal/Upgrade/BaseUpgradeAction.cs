using System;
using System.Collections;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Publishing.Internal.Upgrade;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public abstract class BaseUpgradeAction
{
	private const string FieldSourceId = "http://schemas.microsoft.com/sharepoint/v3";

	internal const string XmlAttrSourceId = "SourceID";

	internal const string XmlAttrCanToggleHidden = "CanToggleHidden";

	private SPLog log;

	private SPSite site;

	protected SPLog Log => log;

	protected SPSite Site
	{
		get
		{
			return site;
		}
		set
		{
			site = value;
		}
	}

	public BaseUpgradeAction(SPSite site, SPLog log)
	{
		this.site = site;
		this.log = log;
	}

	protected virtual bool ShouldUpgrade()
	{
		bool result = true;
		if (!PublishingSite.IsPublishingSite(Site))
		{
			Log.InfoTag(2467235u, "DEBUG: BaseUpgradeAction: Skip updating non-Publishing site");
			result = false;
		}
		if (Site.WebApplication is SPAdministrationWebApplication)
		{
			Log.InfoTag(2467264u, "DEBUG: BaseUpgradeAction: Skip updating central admin site");
			result = false;
		}
		return result;
	}

	public void Upgrade()
	{
		Upgrade(siteCollectionOnly: false);
	}

	public void Upgrade(bool siteCollectionOnly)
	{
		Log.DebugTag(2467265u, "ENTER -- BaseUpgradeAction::Upgrade(), site = {0}", Site.Url);
		if (ShouldUpgrade())
		{
			Log.InfoTag(2467266u, "This site is a PublishingSite, upgrade will be performed.");
			UpgradePublishingSite(Site);
			if (!siteCollectionOnly)
			{
				ContentIterator contentIterator = new ContentIterator();
				contentIterator.ProcessSite(Site, delegate(SPWeb upgradeWeb)
				{
					if (PublishingWeb.IsPublishingWeb(upgradeWeb))
					{
						UpgradePublishingWeb(upgradeWeb);
					}
					else
					{
						Log.InfoTag(2467267u, "BaseUpgradeAction: This web is not a PublishingWeb, skip upgrade: {0}", upgradeWeb.Url);
					}
				}, delegate(SPWeb upgradeWeb, Exception ex)
				{
					Log.WarningTag(2467268u, "BaseUpgradeAction: UpgradePublishingWeb failed for web: '{0}'", ex, upgradeWeb.Url);
					return false;
				});
			}
			if (Site.WebApplication is SPAdministrationWebApplication)
			{
				Log.InfoTag(2467269u, "BaseUpgradeAction: This site is a Central Admin site, upgrade will be performed.");
				UpgradeCentralAdminSite(Site);
			}
		}
		else
		{
			Log.InfoTag(2467270u, "BaseUpgradeAction: ShouldUpgrade() returned false, skip upgrade.");
		}
		Log.DebugTag(2467271u, "EXIT -- BaseUpgradeAction::Upgrade");
	}

	protected static SPList TryGetListFromWebProperty(SPLog log, SPWeb web, string listIdPropertyName)
	{
		return TryGetListFromWebProperty(log, web, listIdPropertyName, "GetListFromWebProperty");
	}

	protected static SPList TryGetListFromWebProperty(SPLog log, SPWeb web, string listIdPropertyName, string logTag)
	{
		string text = "Get List From Web Property [" + listIdPropertyName + "]";
		log.Info(logTag + " -- START -- " + text);
		if (web == null || string.IsNullOrEmpty(listIdPropertyName))
		{
			log.Warning(string.Format("{0} -- Empty argument encountered - web[{1}] listIdPropertyName[{2}]", logTag, (web == null) ? "{null}" : "{not null}", listIdPropertyName));
			return null;
		}
		Hashtable hashtable = null;
		try
		{
			hashtable = web.AllProperties;
		}
		catch (SPException exception)
		{
			string output = $"{logTag} -- Could not retrieve SPWeb.AllProperties for web {web.Url}[{web.ID}]";
			log.Warning(output, exception);
			return null;
		}
		Guid guidProperty = CommonUtilities.GetGuidProperty(hashtable, listIdPropertyName, Guid.Empty);
		if (Guid.Empty == guidProperty)
		{
			log.Warning($"{logTag} -- Could not retrieve listIdPropertyName[{listIdPropertyName}] for web {web.Url}[{web.ID}]");
			return null;
		}
		SPList sPList = null;
		try
		{
			sPList = web.Lists[guidProperty];
		}
		catch (ArgumentException exception2)
		{
			string output2 = string.Format("{0} -- Could not retrieve list with ID [{1}] for web {2}[{3}].  ArgumentException was thrown.", logTag, guidProperty.ToString("B", CultureInfo.InvariantCulture), web.Url, web.ID);
			log.Warning(output2, exception2);
		}
		catch (SPException ex)
		{
			string text2 = ex.ErrorCode.ToString(CultureInfo.InvariantCulture);
			text2 = ((-2130575322 != ex.ErrorCode) ? ("[" + text2 + "]") : ("[ListDoesNotExist:" + text2 + "]"));
			string output3 = string.Format("{0} -- Could not retrieve list with ID [{1}] for web {2}[{3}].  SPException was thrown {4}.", logTag, guidProperty.ToString("B", CultureInfo.InvariantCulture), web.Url, web.ID, text2);
			log.Warning(output3, ex);
		}
		if (sPList != null)
		{
			log.Info(string.Format("{0} -- Successfully retrieved list {1}[{2}] in web {3}[{4}].", logTag, sPList.Title, guidProperty.ToString("B", CultureInfo.InvariantCulture), web.Url, web.ID));
		}
		log.Info(logTag + " -- END -- " + text);
		return sPList;
	}

	protected void UninstallFeatures(Guid[] featureGuids)
	{
		SPFarm local = SPFarm.Local;
		foreach (Guid guid in featureGuids)
		{
			Log.InfoTag(2467272u, "Uninstalling Feature Definition {0}", guid);
			SPFeatureDefinition sPFeatureDefinition = local.FeatureDefinitions[guid];
			if (sPFeatureDefinition != null)
			{
				local.FeatureDefinitions.Remove(guid, force: true);
				Log.InfoTag(2467273u, "Uninstalled Feature Definition {0}", guid);
			}
			else
			{
				Log.InfoTag(2467274u, "Uninstall not needed for Feature Definition {0} (since it is not installed)", guid);
			}
		}
	}

	protected void InstallFeatures(Guid[] featureGuids, string[] featurePaths)
	{
		SPFarm local = SPFarm.Local;
		for (int i = 0; i < featureGuids.Length; i = checked(i + 1))
		{
			Guid guid = featureGuids[i];
			string text = featurePaths[i];
			Log.InfoTag(2467275u, "Installing Feature Definition {0} from {1}", guid, text);
			SPFeatureDefinition sPFeatureDefinition = local.FeatureDefinitions[guid];
			if (sPFeatureDefinition == null)
			{
				local.FeatureDefinitions.Add(text, guid);
				Log.InfoTag(2467276u, "Installed Feature Definition {0}", guid);
			}
			else
			{
				Log.InfoTag(2467277u, "Install not needed for Feature Definition {0} (since it is already installed from {1})", guid, sPFeatureDefinition.RootDirectory);
			}
		}
	}

	protected void DeactivateFeatures(SPFeatureCollection features, Guid[] featureGuids)
	{
		foreach (Guid featureGuid in featureGuids)
		{
			DeactivateFeature(features, featureGuid);
		}
	}

	protected void DeactivateFeature(SPFeatureCollection features, Guid featureGuid)
	{
		SPFeature sPFeature = features[featureGuid];
		if (sPFeature != null)
		{
			Log.InfoTag(2467278u, "Deactive publishing-feature {0} on global portal {1}", featureGuid, Site.ServerRelativeUrl);
			bool force = true;
			features.Remove(featureGuid, force);
		}
		else
		{
			Log.InfoTag(2467279u, "Skipping Deactive web-feature {0} on global portal {1} since it isn't active", featureGuid, Site.ServerRelativeUrl);
		}
	}

	protected void ActivateFeatures(SPFeatureCollection features, Guid[] featureGuids)
	{
		foreach (Guid featureGuid in featureGuids)
		{
			ActivateFeature(features, featureGuid);
		}
	}

	protected void ActivateFeature(SPFeatureCollection features, Guid featureGuid)
	{
		SPFeature sPFeature = features[featureGuid];
		if (sPFeature == null)
		{
			Log.InfoTag(2467280u, "Activate site collection feature {0} on site {1}", featureGuid, Site.Url);
			sPFeature = features.Add(featureGuid);
			if (sPFeature == null)
			{
				Log.ErrorTag(2467281u, "Feature activation failed for {0}.  Null was returned.", featureGuid);
			}
		}
		else
		{
			Log.InfoTag(2467282u, "Skipping activate of site-feature {0} on site {1} since it is already active", featureGuid, Site.Url);
		}
	}

	protected virtual void UpgradePublishingSite(SPSite site)
	{
	}

	protected virtual void UpgradePublishingWeb(SPWeb web)
	{
	}

	protected virtual void UpgradeCentralAdminSite(SPSite site)
	{
	}

	protected static void TryDeleteFile(SPLog log, SPFolder folder, string fileName)
	{
		TryDeleteFile(log, folder, fileName, "DeleteFile");
	}

	protected internal static void TryDeleteFile(SPLog log, SPFile file)
	{
		TryDeleteFile(log, file, "DeleteFile");
	}

	protected internal static void TryDeleteFile(SPLog log, SPFile file, string logTag)
	{
		CommonUtilities.ConfirmNotNull(file, "file");
		log.Info(logTag + " -- START -- Delete File " + file.Name);
		try
		{
			CommonUtilities.DeleteFile(file);
		}
		catch (SPException exception)
		{
			string output = logTag + "DeleteFile -- " + file.Name + " file could not be deleted. SPException occured.";
			log.Warning(output, exception);
		}
		log.Info(logTag + " -- END -- Delete File " + file.Name);
	}

	protected static void TryDeleteFile(SPLog log, SPFolder folder, string fileName, string logTag)
	{
		CommonUtilities.ConfirmNotNullOrEmpty(fileName, "fileName");
		CommonUtilities.ConfirmNotNull(folder, "folder");
		try
		{
			SPFile fileInFolder = ContentIterator.GetFileInFolder(folder, fileName);
			TryDeleteFile(log, fileInFolder, logTag);
		}
		catch (ArgumentException exception)
		{
			string output = logTag + " -- " + fileName + " file could not be deleted. ArgumentException occured.";
			log.Warning(output, exception);
		}
	}

	protected static void TryDeleteFolder(SPLog log, SPFolder folder)
	{
		log.Info("Begin Delete Folder " + folder.ServerRelativeUrl);
		try
		{
			CommonUtilities.DeleteFolder(folder);
			log.Info("End Delete Folder " + folder.ServerRelativeUrl);
		}
		catch (ArgumentException ex)
		{
			log.Warning($"Delete Folder FAILED. Url: '{folder.ServerRelativeUrl}'  Exception: {ex.ToString()}");
		}
		catch (SPException ex2)
		{
			log.Warning($"Delete Folder FAILED. Url: '{folder.ServerRelativeUrl}'  Exception: {ex2.ToString()}");
		}
	}

	protected static void TryDeleteList(SPLog log, SPList list)
	{
		log.Info($"Begin Delete List named '{list.Title}' at '{list.ParentWebUrl}'");
		try
		{
			CommonUtilities.DeleteList(list);
			log.Info($"End Delete List named '{list.Title}' at '{list.ParentWebUrl}'");
		}
		catch (ArgumentException ex)
		{
			log.Warning($"Delete List FAILED for list named '{list.Title}' at '{list.ParentWebUrl}'. Exception: '{ex.ToString()}'");
		}
		catch (SPException ex2)
		{
			log.Warning($"Delete List FAILED for list named '{list.Title}' at '{list.ParentWebUrl}'. Exception: '{ex2.ToString()}'");
		}
	}

	protected static void TryDeleteList(SPLog log, SPWeb web, string listName)
	{
		log.Info($"Begin Delete list \"{listName}\"");
		SPList sPList;
		try
		{
			sPList = Store.GetListByUrl(web, listName);
		}
		catch (Exception ex)
		{
			sPList = null;
			log.Info($"list not found, exception = {ex.ToString()}");
		}
		if (sPList != null)
		{
			try
			{
				if (!sPList.AllowDeletion)
				{
					log.Info("Change AllowDeletion property on the list from false to true");
					sPList.AllowDeletion = true;
					sPList.Update();
				}
				sPList.Delete();
			}
			catch (SPException ex2)
			{
				log.Error($"Delete list FAILED. listId: '{sPList.ID}'  Exception: {ex2.ToString()}");
			}
		}
		log.Info("End deleting list ");
	}

	protected static SPFile TryGetFile(SPLog log, SPFolder folder, string fileName)
	{
		return TryGetFile(log, folder, fileName, "GetFile");
	}

	protected static SPFile TryGetFile(SPLog log, SPFolder folder, string fileName, string logTag)
	{
		string text = "Get File " + fileName;
		log.Info(logTag + " -- START -- " + text);
		SPFile result = null;
		try
		{
			result = ContentIterator.GetFileInFolder(folder, fileName);
		}
		catch (ArgumentException exception)
		{
			string output = logTag + " -- " + fileName + " file could not be retrieved. ArgumentException occured.";
			log.Warning(output, exception);
		}
		catch (SPException exception2)
		{
			string output2 = logTag + " -- " + fileName + " file could not be retrieved. SPException occured.";
			log.Warning(output2, exception2);
		}
		log.Info(logTag + " -- END -- " + text);
		return result;
	}

	protected static SPFile TryGetCheckedOutFileFromRootWeb(SPLog log, SPSite site, SPFolder folder, string fileName)
	{
		return TryGetCheckedOutFileFromRootWeb(log, site, folder, fileName, "GetFileAndCheckout");
	}

	protected static SPFile TryGetCheckedOutFileFromRootWeb(SPLog log, SPSite site, SPFolder folder, string fileName, string logTag)
	{
		if (!folder.ParentWeb.IsRootWeb)
		{
			string text = $"TryGetCheckedOutFileFromRootWeb called with a folder that is not in a root web.  folder.Url: {folder.Url}";
			log.Error(text);
			throw new SPException(text);
		}
		string text2 = "Get File And Checkout " + fileName + " in folder " + folder.Url;
		log.Info(logTag + " -- START -- " + text2);
		SPFile sPFile = TryGetFile(log, folder, fileName, logTag);
		if (sPFile != null && sPFile.Exists)
		{
			if (sPFile.CheckOutType != SPFile.SPCheckOutType.None)
			{
				log.Info($"Force-checking-in the checked-out file {fileName} in folder {folder.Url}");
				try
				{
					using SPSite sPSite = new SPSite(folder.ParentWeb.Site.ID, sPFile.CheckedOutBy.UserToken);
					using SPWeb sPWeb = sPSite.OpenWeb(folder.ParentWeb.ServerRelativeUrl);
					SPFile file = sPWeb.GetFile(sPFile.ServerRelativeUrl);
					file.CheckIn(Resources.GetString("UpgradeForceCheckinComment"), SPCheckinType.MinorCheckIn);
					file.Update();
				}
				catch (SPException exception)
				{
					log.Warning($"failed to checkin checked-out file {fileName} in folder {folder.Url}, trying to undo checkout", exception);
					try
					{
						sPFile.UndoCheckOut();
						sPFile.Update();
					}
					catch (SPException exception2)
					{
						log.Error($"failed to undo checkout of file {fileName} in folder {folder.Url}", exception2);
					}
				}
				string serverRelativeUrl = sPFile.ServerRelativeUrl;
				site.RootWeb.Close();
				sPFile = site.RootWeb.GetFile(serverRelativeUrl);
			}
			sPFile.CheckOut();
		}
		log.Info(logTag + " -- END -- " + text2);
		return sPFile;
	}

	protected static void TryMoveFolder(SPLog log, SPFolder folder, string newUrl)
	{
		TryMoveFolder(log, folder, newUrl, "MoveFolder");
	}

	protected static void TryMoveFolder(SPLog log, SPFolder folder, string newUrl, string logTag)
	{
		string text = "Move Folder " + newUrl;
		log.Info(logTag + " -- START -- " + text);
		try
		{
			folder.MoveTo(newUrl);
		}
		catch (ArgumentException exception)
		{
			string output = logTag + " -- " + folder.Url + " folder could not be moved to " + newUrl + ". ArgumentException occured.";
			log.Warning(output, exception);
		}
		catch (SPException exception2)
		{
			string output2 = logTag + " -- " + folder.Url + " folder could not be moved to " + newUrl + ". SPException occured.";
			log.Warning(output2, exception2);
		}
		log.Info(logTag + " -- END -- " + text);
	}

	protected static void TryMoveFile(SPLog log, SPFile file, string newUrl)
	{
		TryMoveFile(log, file, newUrl, "MoveFile");
	}

	protected static void TryMoveFile(SPLog log, SPFile file, string newUrl, string logTag)
	{
		string text = "Move File from " + file.Url + " to " + newUrl;
		log.Info(logTag + " -- START -- " + text);
		try
		{
			file.MoveTo(newUrl);
		}
		catch (ArgumentException exception)
		{
			string output = logTag + " -- " + file.Url + " folder could not be moved to " + newUrl + ". ArgumentException occured.";
			log.Warning(output, exception);
		}
		catch (SPException exception2)
		{
			string output2 = logTag + " -- " + file.Url + " folder could not be moved to " + newUrl + ". SPException occured.";
			log.Warning(output2, exception2);
		}
		log.Info(logTag + " -- END -- " + text);
	}

	protected static void TryAddOrReplaceFileInFolder(SPLog log, SPFolder folder, string fileName, string content)
	{
		TryAddOrReplaceFileInFolder(log, folder, fileName, content, "AddOrReplaceFileInFolder");
	}

	protected static void TryAddOrReplaceFileInFolder(SPLog log, SPFolder folder, string fileName, string content, string logTag)
	{
		string text = "Add or Replace File (" + fileName + ") In Folder (" + folder.Name + ")";
		log.Info(logTag + " -- START -- " + text);
		try
		{
			ProvisioningHelper.AddOrReplaceFileInFolder(folder, fileName, content);
		}
		catch (ArgumentException exception)
		{
			string output = logTag + " -- " + fileName + " file could not be updated. ArgumentException occured.";
			log.Warning(output, exception);
		}
		catch (SPException exception2)
		{
			string output2 = logTag + " -- " + fileName + " file could not be updated. SPException occured.";
			log.Warning(output2, exception2);
		}
		log.Info(logTag + " -- END -- " + text);
	}

	protected static SPFolder TryGetFolder(SPLog log, SPFolder folder, string folderName)
	{
		return TryGetFolder(log, folder, folderName, "GetFolder");
	}

	protected static SPFolder TryGetFolder(SPLog log, SPFolder folder, string folderName, string logTag)
	{
		string text = "Get Folder " + folderName;
		log.Info(logTag + " -- START -- " + text);
		SPFolder subFolder = SPFolderHierarchy.GetSubFolder(folder, folderName, fEnsure: false);
		if (subFolder == null)
		{
			string output = logTag + " -- " + folderName + " folder could not be retrieved.";
			log.Info(output);
		}
		log.Info(logTag + " -- END -- " + text);
		return subFolder;
	}

	protected internal static SPField TryGetField(SPLog log, SPFieldCollection fields, string internalFieldName)
	{
		SPField sPField = null;
		try
		{
			sPField = fields.GetFieldByInternalName(internalFieldName);
		}
		catch (ArgumentException)
		{
			sPField = null;
			log.Info($"Couldn't get field named '{internalFieldName}'");
		}
		catch (Exception exception)
		{
			sPField = null;
			log.Warning($"Couldn't get field named '{internalFieldName}'", exception);
		}
		return sPField;
	}

	protected static SPField TryGetField(SPLog log, SPFieldCollection fields, Guid fieldId)
	{
		SPField sPField = null;
		try
		{
			sPField = fields[fieldId];
		}
		catch (ArgumentException exception)
		{
			sPField = null;
			log.Info($"Couldn't get field with Id '{fieldId}'", exception);
		}
		catch (Exception exception2)
		{
			sPField = null;
			log.Warning($"Couldn't get field with Id '{fieldId}'", exception2);
		}
		return sPField;
	}

	internal static SPContentType TryGetContentType(SPLog log, SPContentTypeCollection contentTypes, SPContentTypeId contentTypeId)
	{
		SPContentType sPContentType = null;
		try
		{
			sPContentType = contentTypes[contentTypeId];
		}
		catch (Exception exception)
		{
			sPContentType = null;
			log.Warning(string.Format(CultureInfo.InvariantCulture, "Couldn't get contentType with Id '{0}'", new object[1] { contentTypeId }), exception);
		}
		return sPContentType;
	}

	protected SPList TryGetListByUrl(SPWeb web, string listUrlName)
	{
		return TryGetListByUrl(Log, web, listUrlName);
	}

	internal static SPList TryGetListByUrl(SPLog log, SPWeb web, string listUrlName)
	{
		log.Info("Start: TryGetListByUrl('" + listUrlName + "')");
		SPList result = null;
		if (web == null || string.IsNullOrEmpty(listUrlName))
		{
			log.Info("TryGetListByUrl: Null input encountered");
			return result;
		}
		try
		{
			result = Store.GetListByUrl(web, listUrlName);
			log.Info("TryGetListByUrl: Got List '" + listUrlName + "'");
		}
		catch (ArgumentException exception)
		{
			log.Info("ArgumentException in TryGetListByUrl", exception);
			result = null;
		}
		catch (SPException ex)
		{
			if (-2130575322 == ex.ErrorCode)
			{
				log.Info("Couldn't find list in TryGetListByUrl('" + listUrlName + "') because it has been deleted");
			}
			else
			{
				log.Warning("SPException in TryGetListByUrl('" + listUrlName + "')", ex);
			}
			result = null;
		}
		catch (FileNotFoundException exception2)
		{
			log.Info("FileNotFoundException in TryGetListByUrl('" + listUrlName + "')", exception2);
			result = null;
		}
		log.Info("End: TryGetListByUrl('" + listUrlName + "')");
		return result;
	}

	protected SPList TryGetListByDisplayName(SPWeb web, string localizedListTitle)
	{
		Log.InfoTag(2467283u, "Start: TryGetListByDisplayName('" + localizedListTitle + "')");
		SPList result = null;
		if (web == null || string.IsNullOrEmpty(localizedListTitle))
		{
			Log.InfoTag(2467284u, "TryGetListByDisplayName: Null input encountered");
			return result;
		}
		try
		{
			result = web.Lists[localizedListTitle];
			Log.InfoTag(2467285u, "TryGetListByDisplayName: Got List '" + localizedListTitle + "'");
		}
		catch (ArgumentException exception)
		{
			Log.InfoTag(2467286u, "ArgumentException in TryGetListByDisplayName", exception);
			result = null;
		}
		catch (SPException ex)
		{
			if (-2130575322 == ex.ErrorCode)
			{
				Log.InfoTag(2467287u, "Couldn't find list in TryGetListByDisplayName('" + localizedListTitle + "') because it has been deleted");
			}
			else
			{
				Log.WarningTag(2467288u, "SPException in TryGetListByDisplayName('" + localizedListTitle + "')", ex);
			}
			result = null;
		}
		catch (FileNotFoundException exception2)
		{
			Log.InfoTag(2467289u, "FileNotFoundException in TryGetListByDisplayName('" + localizedListTitle + "')", exception2);
			result = null;
		}
		Log.InfoTag(2467290u, "End: TryGetListByDisplayName('" + localizedListTitle + "')");
		return result;
	}

	protected void UpgradeFields(SPSite site, OOTBFieldUpgradeInfo[] fieldsToUpgrade)
	{
		for (int i = 0; i < fieldsToUpgrade.Length; i++)
		{
			OOTBFieldUpgradeInfo oOTBFieldUpgradeInfo = fieldsToUpgrade[i];
			Log.InfoTag(2467291u, "Begin - UpdateField id {0} ", oOTBFieldUpgradeInfo.fieldId);
			SPField sPField = TryGetField(Log, site.RootWeb.Fields, oOTBFieldUpgradeInfo.fieldId);
			if (sPField != null)
			{
				if (!string.IsNullOrEmpty(oOTBFieldUpgradeInfo.sourceId))
				{
					FieldHelper.SetSourceId(sPField, "http://schemas.microsoft.com/sharepoint/v3", Log);
				}
				bool? canToggleHidden = oOTBFieldUpgradeInfo.canToggleHidden;
				if (canToggleHidden.HasValue)
				{
					bool? canToggleHidden2 = oOTBFieldUpgradeInfo.canToggleHidden;
					FieldHelper.SetCanToggleHidden(sPField, canToggleHidden2.Value, Log);
				}
				Log.InfoTag(2467292u, "End -- UpdateField id {0} ", oOTBFieldUpgradeInfo.fieldId);
			}
			else
			{
				Log.WarningTag(2467293u, "Fail - UpdateField id {0}. Was not found", oOTBFieldUpgradeInfo.fieldId);
			}
		}
	}

	protected void TryAddFieldToContentType(SPWeb rootWeb, SPContentTypeId contentTypeId, SPField addField)
	{
		Log.InfoTag(2467294u, string.Format(CultureInfo.InvariantCulture, "Begin: Upgrade Content Type {0}.", new object[1] { contentTypeId }));
		SPContentType sPContentType = TryGetContentType(Log, rootWeb.AvailableContentTypes, contentTypeId);
		if (sPContentType != null)
		{
			Log.InfoTag(2467295u, string.Format(CultureInfo.InvariantCulture, "Found Content Type {0}.", new object[1] { contentTypeId }));
			SPField sPField = TryGetField(Log, sPContentType.Fields, addField.Id);
			if (sPField == null)
			{
				Log.InfoTag(2467296u, string.Format(CultureInfo.InvariantCulture, "Begin: Add Field {1} to Content Type {0}.", new object[2] { contentTypeId, addField.InternalName }));
				sPContentType.Fields.Add(addField);
				sPContentType.Update(updateChildren: true);
				Log.InfoTag(2467297u, string.Format(CultureInfo.InvariantCulture, "End: Add Field {1} to Content Type {0}.", new object[2] { contentTypeId, addField.InternalName }));
			}
		}
		else
		{
			Log.WarningTag(2467298u, string.Format(CultureInfo.InvariantCulture, "Could not find Content Type {0}.", new object[1] { contentTypeId }));
		}
		Log.InfoTag(2467299u, string.Format(CultureInfo.InvariantCulture, "End: Upgrade Content Type {0}.", new object[1] { contentTypeId }));
	}

	protected void RenameRoleDefinition(SPRoleDefinitionCollection roles, string oldName, string newName)
	{
		Log.InfoTag(2467328u, "Start: Rename role definition from " + oldName + " to " + newName);
		CommonUtilities.ConfirmNotNull(roles, "roles");
		try
		{
			SPRoleDefinition sPRoleDefinition = roles[oldName];
			sPRoleDefinition.Name = newName;
			sPRoleDefinition.Update();
			Log.InfoTag(2467329u, "End - Renamed role definition to " + newName);
		}
		catch (SPException)
		{
			Log.InfoTag(2467330u, "Skip role definition upgrade. Cannot find a role definition with name " + oldName);
		}
	}

	protected void DeleteGroup(SPGroupCollection groups, string oldGroupName)
	{
		Log.InfoTag(2467331u, "Start: DeleteGroup named " + oldGroupName);
		CommonUtilities.ConfirmNotNull(groups, "groups");
		try
		{
			SPGroup sPGroup = groups[oldGroupName];
			if (sPGroup.Users.Count <= 1)
			{
				Log.InfoTag(2467332u, "Start: Delete group named " + oldGroupName);
				groups.Remove(oldGroupName);
				Log.InfoTag(2467333u, "End; Deleted group named " + oldGroupName);
			}
			else
			{
				Log.InfoTag(2467334u, "Skip: DeleteGroup since it has >1 members. GroupName: " + oldGroupName);
			}
		}
		catch (SPException)
		{
			Log.InfoTag(2467335u, "Skip: DeleteGroup. Cannot find a group with name " + oldGroupName);
		}
	}
}
