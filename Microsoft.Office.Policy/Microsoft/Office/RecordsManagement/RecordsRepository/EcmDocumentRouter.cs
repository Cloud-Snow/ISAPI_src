using System;
using System.Collections;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Xml;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.DocumentManagement.DocumentSets;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.Holds;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.RecordsManagement.PolicyFeatures;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.RecordsRepository;

public class EcmDocumentRouter
{
	private const string s_strTargetListCurrentFolder = "dlc_CurrentFolder";

	private const string s_strTargetListCurrentFileCount = "dlc_CurrentFileCount";

	private const int MAX_FILES_PER_FOLDER = 2000;

	internal const string ContentTypeFieldName = "_ComparableContentTypeName";

	internal const string FileNameParam = "FileName";

	internal const string FinalUrlParam = "Fnl";

	internal const string LinkUrlParam = "Lnk";

	internal const string RootFolderParam = "RootFolder";

	internal const string DisplayTypeParam = "MType";

	internal const string IsDocSetParam = "IsDocSet";

	internal const string MessageSuccess = "Success";

	internal const string MessageNoRulesMatched = "NoRulesMatched";

	internal const string MessageTargetNotFound = "TargetNotFound";

	internal const string MessageNotYetApproved = "NotYetApproved";

	internal const string DocumentMissingProperties = "MissingProps";

	internal const uint MAX_ROUTING_MILLISECONDS = 3000u;

	internal const string UniversalContentType = "*";

	internal static string PropagatedPropertiesXmlKey = RouterFieldNames.RoutingExistingProperties;

	internal EcmDocumentRoutingWeb edrWeb;

	private SPWeb parentWeb;

	private EcmDocumentRouterRuleCollection routingRules;

	private TaxonomySession taxSession;

	internal TaxonomySession RouterTaxonomySession
	{
		get
		{
			if (taxSession == null)
			{
				taxSession = new TaxonomySession(parentWeb.Site);
			}
			return taxSession;
		}
	}

	internal EcmDocumentRouterRuleCollection RoutingRules
	{
		get
		{
			if (routingRules == null)
			{
				routingRules = edrWeb.ElevatedCachedRuleList;
			}
			return routingRules;
		}
	}

	internal EcmDocumentRouter(EcmDocumentRoutingWeb edrWeb)
	{
		this.edrWeb = edrWeb;
		parentWeb = edrWeb.ContextWeb;
		parentWeb.Lists.IncludeRootFolder = true;
	}

	public string GetFinalRoutingDestinationFolderUrl(SPListItem itemToRoute)
	{
		EcmDocumentRouterResultProperties resultProps;
		return GetFinalRoutingDestinationFolderUrl(itemToRoute, null, out resultProps);
	}

	private string GetFinalRoutingDestinationFolderUrl(SPListItem itemToRoute, Hashtable properties, out EcmDocumentRouterResultProperties resultProps)
	{
		if (properties == null)
		{
			properties = GetHashtableForListItemProperties(itemToRoute, dropSharePointGroups: false);
		}
		return GetFinalRoutingDestinationFolderUrl(properties, out resultProps);
	}

	public string GetFinalRoutingDestinationFolderUrl(RecordsRepositoryProperty[] rrpProperties, string contentTypeName)
	{
		Hashtable hashtableForRecordsRepositoryProperties = GetHashtableForRecordsRepositoryProperties(rrpProperties, contentTypeName);
		EcmDocumentRouterResultProperties resultProps;
		return GetFinalRoutingDestinationFolderUrl(hashtableForRecordsRepositoryProperties, out resultProps);
	}

	public bool RouteFileToFinalDestination(SPListItem itemToRoute, out string finalDestination, out bool wasRoutedToOtherSite)
	{
		edrWeb.DropOffZone.CheckPermissions(SPBasePermissions.AddListItems | SPBasePermissions.EditListItems);
		string finalDestination2 = string.Empty;
		bool wasRoutedToOtherSite2 = false;
		bool routeSucceeded = false;
		SPUser currentUser = SPContext.Current.Web.CurrentUser;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			SPWeb web = itemToRoute.Web;
			SPSite site = web.Site;
			using SPSite sPSite = new SPSite(site.ID, site.SystemAccount.UserToken);
			SPWeb web2 = sPSite.OpenWeb(web.ServerRelativeUrl);
			try
			{
				EcmDocumentRoutingWeb elevatedRoutingWeb = new EcmDocumentRoutingWeb(web2);
				CmsSecurityUtilities.RunWithAllowUnsafeUpdates(web2, delegate
				{
					SPListItem listItem = web2.GetListItem(CommonUtilities.ConcatUrls(web2.ServerRelativeUrl, itemToRoute.Url));
					routeSucceeded = elevatedRoutingWeb.Router.RouteFileToFinalLocationNowAsSystem(listItem, web2, currentUser, string.Empty, out finalDestination2, out var externalRouterProperties);
					wasRoutedToOtherSite2 = externalRouterProperties.IsExternalRouter;
				});
			}
			finally
			{
				if (web2 != null)
				{
					((IDisposable)web2).Dispose();
				}
			}
		});
		finalDestination = finalDestination2;
		wasRoutedToOtherSite = wasRoutedToOtherSite2;
		return routeSucceeded;
	}

	public static Hashtable GetHashtableForRecordsRepositoryProperties(RecordsRepositoryProperty[] properties, string contentTypeName)
	{
		Hashtable routingMetaData = null;
		Hashtable fileMetaData = null;
		GetHashtableForRecordsRepositoryProperties(properties, contentTypeName, out fileMetaData, out routingMetaData);
		return routingMetaData;
	}

	public static SPFile SaveFileToFinalLocation(EcmDocumentRoutingWeb edrWeb, SPFolder targetFolder, Stream fileStream, string fileName, string originalFilePath, Hashtable fileProperties, SPUser fileAuthor, bool overrideVersioning, string checkInComment)
	{
		CommonUtilities.ConfirmNotNull(edrWeb, "edrWeb");
		CommonUtilities.ConfirmNotNull(targetFolder, "targetFolder");
		CommonUtilities.ConfirmNotNull(fileStream, "fileStream");
		CommonUtilities.ConfirmNotNull(fileProperties, "fileProperties");
		CommonUtilities.ConfirmNotNullOrEmptyString(fileName, "fileName");
		string value = (string)fileProperties["ContentType"];
		string value2 = (string)fileProperties[SPBuiltInFieldId.ContentType.ToString()];
		if (string.IsNullOrEmpty(value) && !string.IsNullOrEmpty(value2))
		{
			fileProperties["ContentType"] = value2;
		}
		bool resetLookupIDs = false;
		SPFile fileFinal = null;
		try
		{
			CmsSecurityUtilities.RunWithAllowUnsafeUpdates(edrWeb.ContextWeb, delegate
			{
				fileFinal = SaveFileToFinalLocation(edrWeb, targetFolder, originalFilePath, fileName, fileProperties, fileStream, fileAuthor, fileAuthor, DateTime.Now, DateTime.Now, checkInComment, overrideVersioning, 1, resetLookupIDs);
			});
		}
		catch (SPException ex)
		{
			fileFinal = null;
			ULS.SendTraceTag(1667642984u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "Routing Engine: File {0} could not be routed to {1} : {2}", originalFilePath, targetFolder.ServerRelativeUrl, ex.Message);
		}
		return fileFinal;
	}

	internal bool RouteFileToFinalLocationNowAsSystem(SPListItem itemToRoute, SPWeb currentParentWeb, SPUser originalUser, string checkInComment, out string routedDestination, out ExternalRoutingResultProperties externalRouterProperties)
	{
		MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper("Route File Now", 3000u, 20, 16);
		using (monitoredScopeWrapper.CreateScope())
		{
			externalRouterProperties = default(ExternalRoutingResultProperties);
			Hashtable hashtableForListItemProperties = GetHashtableForListItemProperties(itemToRoute, dropSharePointGroups: false);
			EcmDocumentRouterResultProperties resultProps;
			string finalRoutingDestinationFileUrlAsSystem = GetFinalRoutingDestinationFileUrlAsSystem(itemToRoute, hashtableForListItemProperties, itemToRoute.Name, out resultProps);
			bool isExternalRouter = resultProps.IsExternalRouter;
			routedDestination = finalRoutingDestinationFileUrlAsSystem;
			if (string.IsNullOrEmpty(finalRoutingDestinationFileUrlAsSystem) && !isExternalRouter)
			{
				if (resultProps.Result == DocumentRoutingResultType.MissingRequiredProperties)
				{
					string text = ((itemToRoute != null) ? itemToRoute.Url : "<null>");
					ULS.SendTraceTag(1647539052u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: Did not route item {0} because item was missing required properties.", text);
				}
				else
				{
					string text2 = ((itemToRoute != null) ? itemToRoute.Url : "<null>");
					ULS.SendTraceTag(1902537323u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: Did not route item {0} because no destination was returned from the evalutated rules.", text2);
				}
				return false;
			}
			SPFile file = itemToRoute.File;
			Stream fileContentStream = file.OpenBinaryStream();
			try
			{
				if (resultProps.ICustomRouter != null)
				{
					SPUser fileModifiedBy = Utility.GetFileModifiedBy(file);
					if (ExecuteCustomRouter(itemToRoute, (fileModifiedBy != null) ? fileModifiedBy.LoginName : string.Empty, fileContentStream, ref resultProps) != CustomRouterResult.SuccessContinueProcessing)
					{
						routedDestination = string.Empty;
						return true;
					}
				}
				if (isExternalRouter)
				{
					SPOfficialFileHost matchingHost = GetMatchingHost(currentParentWeb.Site, resultProps.ExternalRouterName);
					matchingHost.Action = SPOfficialFileAction.Move;
					SPUser fileModifiedBy2 = Utility.GetFileModifiedBy(file);
					externalRouterProperties.IsExternalRouter = isExternalRouter;
					externalRouterProperties.ExternalRouterResult = RouteFileNowExternalToWeb(matchingHost, (fileModifiedBy2 != null) ? fileModifiedBy2.LoginName : string.Empty, itemToRoute, file, currentParentWeb, () => fileContentStream, ref routedDestination, out var _);
					return RouteSucceeded(externalRouterProperties.ExternalRouterResult);
				}
				return RouteFileNowInternalToWeb(itemToRoute, file, fileContentStream, hashtableForListItemProperties, finalRoutingDestinationFileUrlAsSystem, resultProps, originalUser, checkInComment, ref routedDestination);
			}
			finally
			{
				if (fileContentStream != null)
				{
					((IDisposable)fileContentStream).Dispose();
				}
			}
		}
	}

	private CustomRouterResult ExecuteCustomRouter(SPListItem itemToRoute, string fileEditor, Stream fileContentStream, ref EcmDocumentRouterResultProperties resultProps)
	{
		if (resultProps == null || resultProps.ICustomRouter == null)
		{
			return CustomRouterResult.SuccessContinueProcessing;
		}
		if (fileContentStream == null)
		{
			throw new ArgumentNullException("fileContentStream");
		}
		SPList sPList = null;
		Guid empty = Guid.Empty;
		string resultDetails = string.Empty;
		CustomRouterResult customRouterResult = CustomRouterResult.SuccessCancelFurtherProcessing;
		string url = itemToRoute.Url;
		ULS.SendTraceTag(1667642986u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "Routing Engine: Routing item {0} through a custom router (ICustomRouter)", itemToRoute.Url);
		List<RecordsRepositoryProperty> rgofp = null;
		RgofpFromListItem(itemToRoute, SPOfficialFileAction.Move, ref rgofp);
		customRouterResult = resultProps.ICustomRouter.OnSubmitFile(edrWeb, resultProps.TargetContentType.LocalizedName, fileEditor, fileContentStream, rgofp.ToArray(), resultProps.FolderFinal, ref resultDetails);
		switch (customRouterResult)
		{
		case CustomRouterResult.SuccessCancelFurtherProcessing:
			ULS.SendTraceTag(1667642989u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: Routing item {0}: Item was passed through a custom router and saved successfully. {1}. Copy in the drop off library deleted.", url, resultDetails);
			try
			{
				itemToRoute.Delete();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1731426930u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.High, "Routing Engine: Deleting item {0} failed with {1}", url, ex.Message);
			}
			break;
		case CustomRouterResult.SuccessContinueProcessing:
			if (sPList != null && !empty.Equals(sPList.ID))
			{
				resultProps.FolderUrl = sPList.RootFolder.ServerRelativeUrl;
			}
			ULS.SendTraceTag(1667642990u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: Routing item {0}: Item was passed through a custom router will be saved to {1}. {2}", itemToRoute.Url, resultProps.FolderUrl, resultDetails);
			break;
		}
		return customRouterResult;
	}

	private static bool IsDocumentSetItemForRouting(SPListItem itemToRoute)
	{
		if (itemToRoute.ContentTypeId.IsChildOf(DlcContentTypeIds.DocumentSet))
		{
			return true;
		}
		SPContentType docSetContentTypeFromShadow = DocumentSet.GetDocSetContentTypeFromShadow(itemToRoute.Web, itemToRoute.ContentType);
		return docSetContentTypeFromShadow != null;
	}

	private static OfficialFileResult TryRouteFileLocally(SPOfficialFileHost host, string submitter, SPListItem itemToRoute, string fileUrl, SPWeb currentParentWeb, Func<Stream> getFileStream, ref List<RecordsRepositoryProperty> rgofp, ref string routedDestination, out string customInfo)
	{
		customInfo = null;
		if ((rgofp == null || rgofp.Count == 0) && IsDocumentSetItemForRouting(itemToRoute))
		{
			rgofp = DocumentSet.RgofpFromListItem(itemToRoute, host.Action);
		}
		OfficialFileResult result;
		if (IsOfficialFileHostLocal(host, currentParentWeb, itemToRoute, out var hostSite, out var hostWeb))
		{
			using (hostSite)
			{
				using (hostWeb)
				{
					RgofpFromListItem(itemToRoute, host.Action, ref rgofp);
					result = OfficialFileCore.SubmitFileCore(hostWeb, getFileStream(), itemToRoute, rgofp.ToArray(), itemToRoute.ContentType.Name, currentParentWeb.Site.MakeFullUrl(fileUrl), submitter, fViaSMTP: false, out var strResultInfo, out customInfo);
					routedDestination = strResultInfo;
				}
			}
		}
		else
		{
			result = OfficialFileResult.RepositoryNotFound;
		}
		return result;
	}

	private static OfficialFileResult RouteFileNowExternalToWeb(SPOfficialFileHost host, string submitter, SPListItem itemToRoute, SPFile fileToRoute, SPWeb currentParentWeb, Func<Stream> getFileStream, ref string routedDestination, out string customInfo)
	{
		List<RecordsRepositoryProperty> rgofp = null;
		OfficialFileResult officialFileResult = TryRouteFileLocally(host, submitter, itemToRoute, fileToRoute.ServerRelativeUrl, currentParentWeb, getFileStream, ref rgofp, ref routedDestination, out customInfo);
		if (RouteSucceeded(officialFileResult))
		{
			SPFile file = itemToRoute.File;
			if (file.CheckOutType != SPFile.SPCheckOutType.None)
			{
				file.UndoCheckOut();
			}
			file.Delete();
		}
		else if (officialFileResult == OfficialFileResult.RepositoryNotFound)
		{
			officialFileResult = fileToRoute.SendToOfficialFile(itemToRoute.ContentType.Name, host, rgofp?.ToArray(), submitter, SPOfficialFileSubmissionMode.Manual, out var additionalInformation);
			if (officialFileResult == OfficialFileResult.Success)
			{
				Utility.ParseSubmissionResult(additionalInformation, out var finalUrl);
				if (!string.IsNullOrEmpty(finalUrl))
				{
					routedDestination = finalUrl;
				}
			}
			else
			{
				routedDestination = additionalInformation;
			}
		}
		return officialFileResult;
	}

	internal static bool RouteSucceeded(OfficialFileResult routerResult)
	{
		if (routerResult != OfficialFileResult.Success)
		{
			return routerResult == OfficialFileResult.MoreInformation;
		}
		return true;
	}

	internal static SPUser GetUserFromItem(SPListItem itemToRoute)
	{
		SPUser sPUser = null;
		if (itemToRoute != null && itemToRoute.File != null)
		{
			sPUser = Utility.GetFileModifiedBy(itemToRoute.File);
		}
		if (sPUser == null)
		{
			sPUser = itemToRoute.Web.CurrentUser;
		}
		return sPUser;
	}

	private bool RouteDocSetNowInternalToWeb(SPListItem itemToRoute, Stream fileStream, SPFolder folderFinal, SPUser originalUser, ref string routedDestination)
	{
		SPContentType docSetContentTypeFromShadow = DocumentSet.GetDocSetContentTypeFromShadow(parentWeb, itemToRoute.ContentType);
		if (docSetContentTypeFromShadow != null)
		{
			try
			{
				string text = Path.GetFileNameWithoutExtension(itemToRoute.Url);
				if (SPFolderHierarchy.TryGetFolderByUrl(folderFinal.ParentWeb, SPUrlUtility.CombineUrl(folderFinal.ServerRelativeUrl, text), fCheckIfExists: true, out var _))
				{
					string uniqueExtension = UniqueExtension.GetUniqueExtension();
					text += uniqueExtension;
				}
				Hashtable hashtable = new Hashtable();
				foreach (SPField field in itemToRoute.ContentType.Fields)
				{
					if (!(field.Id == SPBuiltInFieldId.ContentTypeId) && !(field.Id == SPBuiltInFieldId.ContentType) && itemToRoute[field.Id] != null)
					{
						hashtable.Add(field.Id, itemToRoute[field.Id]);
					}
				}
				if (itemToRoute.Properties["_dlc_KeepDocIdForItems"] != null)
				{
					hashtable.Add("_dlc_KeepDocIdForItems", bool.TrueString);
				}
				DocumentSet documentSet = DocumentSet.Import(fileStream, text, folderFinal, docSetContentTypeFromShadow.Id, hashtable, originalUser);
				if (documentSet != null)
				{
					if (edrWeb.SaveAuditLogs)
					{
						OfficialFileCore.SaveOriginalPropertiesAfterRouting(itemToRoute, documentSet.Item, originalUser);
					}
					routedDestination = itemToRoute.Web.Site.MakeFullUrl(SPUrlUtility.CombineUrl(folderFinal.ServerRelativeUrl, text));
					SPFile file = itemToRoute.File;
					file.Delete();
					return true;
				}
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(943092528u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "Routing docset package {0} from web {1} to the final destination failed with exception {2}", itemToRoute.Url, parentWeb.Url, ex.Message);
			}
		}
		return false;
	}

	internal bool RouteFileNowInternalToWeb(SPListItem itemToRoute, SPFile fileToRoute, Stream fileContent, Hashtable itemProps, string finalDestUrl, EcmDocumentRouterResultProperties resultProps, SPUser originalUser, string checkInComment, ref string routedDestination)
	{
		if (itemToRoute == null)
		{
			throw new ArgumentNullException("itemToRoute");
		}
		SPWeb web = itemToRoute.Web;
		try
		{
			object obj = itemToRoute["_dlc_DocIdPersistId"];
			string a = obj as string;
			if ((obj is bool) ? ((bool)obj) : string.Equals(a, bool.TrueString, StringComparison.OrdinalIgnoreCase))
			{
				itemToRoute["_dlc_DocIdPersistId"] = bool.TrueString;
			}
		}
		catch (ArgumentException ex)
		{
			if (DocumentId.IsFeatureEnabled(web.Site))
			{
				ULS.SendTraceTag(1630893429u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.Unexpected, "The Persist ID field (DocId Feature) is not present on the new item even though the feature is active.  Item URL: {0}, Exception: {1}", itemToRoute.Url, ex.Message);
			}
			else
			{
				ULS.SendTraceTag(1651404592u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.Medium, "The Persist ID field (Document Id Feature) is not present on the new item. Feature is not enabled.  Item URL: {0}, Exception: {1}", itemToRoute.Url, ex.Message);
			}
		}
		if (fileToRoute != null && !string.IsNullOrEmpty(finalDestUrl))
		{
			SPUser sPUser = Utility.GetFileAuthor(fileToRoute) ?? itemToRoute.Web.CurrentUser;
			if (fileToRoute.Name.EndsWith(".zip", StringComparison.OrdinalIgnoreCase))
			{
				bool flag = new SPContentTypeId(resultProps.TargetContentType.ID).IsChildOf(DlcContentTypeIds.DocumentSet);
				if (!flag && fileToRoute.Item != null)
				{
					if (fileToRoute.Item.ContentTypeId.IsChildOf(DlcContentTypeIds.DocumentSet))
					{
						ULS.SendTraceTag(2396826u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Moving unpacked docset");
						flag = true;
					}
					else
					{
						SPContentType docSetContentTypeFromShadow = DocumentSet.GetDocSetContentTypeFromShadow(parentWeb, fileToRoute.Item.ContentType);
						flag = docSetContentTypeFromShadow != null;
					}
				}
				if (flag)
				{
					if (resultProps.Result != DocumentRoutingResultType.MissingRequiredProperties && RouteDocSetNowInternalToWeb(itemToRoute, fileContent, resultProps.FolderFinal, sPUser, ref routedDestination))
					{
						return true;
					}
					return false;
				}
			}
			if (itemProps == null || itemProps.Count <= 0)
			{
				itemProps = GetHashtableForListItemProperties(itemToRoute, dropSharePointGroups: false);
			}
			bool resetLookupIDs = false;
			if (SaveFileToFinalLocation(web, resultProps, itemToRoute.Url, itemProps, fileContent, sPUser, originalUser, fileToRoute.TimeCreated, fileToRoute.TimeLastModified, checkInComment, 1, resetLookupIDs, out var fileFinal))
			{
				if (edrWeb.SaveAuditLogs)
				{
					OfficialFileCore.SaveOriginalPropertiesAfterRouting(itemToRoute, fileFinal.Item, originalUser);
				}
				if (fileFinal.Url != itemToRoute.Url)
				{
					fileToRoute.Delete();
				}
				else
				{
					ULS.SendTraceTag(0u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Not deleting the file since it is routed to same file");
				}
				routedDestination = web.Site.MakeFullUrl(fileFinal.ServerRelativeUrl);
				if (OfficialFileCore.IsCustomProcessingRequired(itemProps, out var arrCustomProperties))
				{
					SPListItem item = fileFinal.Item;
					OfficialFileCore.DoCustomProcessing(item, bInDropOffZone: false, arrCustomProperties);
				}
				return true;
			}
		}
		return false;
	}

	internal bool SaveFileToFinalLocation(SPWeb contextWeb, EcmDocumentRouterResultProperties resultProps, string originalSrcUrl, Hashtable itemProps, Stream fileStream, SPUser author, SPUser originalUser, DateTime timeCreated, DateTime timeLastModified, string checkInComment, int uniqueFileTrialCount, bool resetLookupIDs, out SPFile fileFinal)
	{
		if (resultProps == null)
		{
			throw new ArgumentNullException("resultProps");
		}
		SPFolder folderFinal = resultProps.FolderFinal;
		if (folderFinal == null)
		{
			throw new ArgumentNullException("targetFolder");
		}
		fileFinal = null;
		string fileName = Path.GetFileName(originalSrcUrl);
		try
		{
			if (resultProps.TargetContentType != null && !string.IsNullOrEmpty(resultProps.TargetContentType.LocalizedName))
			{
				itemProps["ContentType"] = resultProps.TargetContentType.LocalizedName;
			}
			fileFinal = SaveFileToFinalLocation(edrWeb, folderFinal, originalSrcUrl, fileName, itemProps, fileStream, author, originalUser, timeCreated, timeLastModified, checkInComment, overrideVersioning: false, uniqueFileTrialCount, resetLookupIDs);
		}
		catch (SPException ex)
		{
			fileFinal = null;
			ULS.SendTraceTag(1667642991u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "Routing Engine: File {0} could not be routed to {1} in site {2} : {3}", originalSrcUrl, folderFinal.ServerRelativeUrl, contextWeb.Url, ex.Message);
		}
		if (fileFinal != null)
		{
			return fileFinal.Exists;
		}
		return false;
	}

	private static SPFile SaveFileToFinalLocation(EcmDocumentRoutingWeb edrWeb, SPFolder targetFolder, string originalSrcUrl, string fileName, Hashtable fileProperties, Stream fileStream, SPUser author, SPUser originalUser, DateTime timeCreated, DateTime timeLastModified, string checkInComment, bool overrideVersioning, int uniqueFileTrialCount, bool resetLookupIDs)
	{
		SPFile sPFile = null;
		SPWeb contextWeb = edrWeb.ContextWeb;
		Hashtable hashtable = new Hashtable();
		hashtable[Utility.RouterMarkedRecord] = true;
		try
		{
			sPFile = targetFolder.Files.Add(fileName, fileStream, hashtable, author, originalUser, timeCreated, timeLastModified, checkInComment, overwrite: false);
			ULS.SendTraceTag(830043702u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: Successfully routed item {0} to {1} in site {2}", originalSrcUrl, sPFile.Url, contextWeb.Url);
		}
		catch (DirectoryNotFoundException)
		{
			ULS.SendTraceTag(1647928696u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.High, "Routing Engine: Routing failed because the target library could not be found.  Intended final destination: {0}", targetFolder.ServerRelativeUrl);
			sPFile = null;
		}
		catch (SPException)
		{
			if (overrideVersioning || edrWeb.Versioning == EcmDocumentRoutingWeb.EcmDocumentRouterVersioningOptions.AppendUniqueSuffixes)
			{
				string urlOfFile = OfficialFileCore.MakeUniqueName(fileName, targetFolder, contextWeb, bIsDocSet: false, uniqueFileTrialCount);
				sPFile = targetFolder.Files.Add(urlOfFile, fileStream, hashtable, author, originalUser, timeCreated, timeLastModified, checkInComment, overwrite: false);
				ULS.SendTraceTag(1651404593u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: Successfully routed item {0} to {1} after a name conflict", originalSrcUrl, sPFile.Url);
			}
			else if (edrWeb.Versioning == EcmDocumentRoutingWeb.EcmDocumentRouterVersioningOptions.UseSharePointVersioning)
			{
				SPList list = contextWeb.GetList(targetFolder.ServerRelativeUrl);
				bool flag = list.EnableVersioning;
				if (flag && IsFileCheckedOut(contextWeb, targetFolder, fileName, originalUser, out var checkedOutToSubmitter))
				{
					flag = checkedOutToSubmitter;
				}
				if (flag)
				{
					sPFile = targetFolder.Files.Add(fileName, fileStream, hashtable, author, originalUser, timeCreated, timeLastModified, checkInComment, overwrite: true);
					ULS.SendTraceTag(1651404594u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: Successfully routed item {0} to {1}. A new version was added to existing file of same name", originalSrcUrl, sPFile.Url);
				}
				else
				{
					string urlOfFile2 = OfficialFileCore.MakeUniqueName(fileName, targetFolder, contextWeb, bIsDocSet: false, uniqueFileTrialCount);
					sPFile = targetFolder.Files.Add(urlOfFile2, fileStream, hashtable, author, originalUser, timeCreated, timeLastModified, checkInComment, overwrite: false);
					ULS.SendTraceTag(1651404595u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: Successfully routed item {0} to {1} after a name conflict. Unique suffix appended since list does not allow versions", originalSrcUrl, sPFile.Url);
				}
			}
		}
		try
		{
			return UpdateProperties(sPFile, fileProperties, resetLookupIDs, targetFolder.ParentWeb.Site.WebApplication.UseClaimsAuthentication);
		}
		catch (SPException ex3)
		{
			if (ex3.ErrorCode == -2130575276)
			{
				string text = contextWeb.Site.MakeFullUrl(SPUrlUtility.CombineUrl(targetFolder.ServerRelativeUrl, fileName));
				ULS.SendMappedEventTag(1735157299u, ULSEvent.eventDlcPolUserFieldResolveFailed_ss, originalSrcUrl, text);
			}
			throw;
		}
	}

	private static SPFile UpdateProperties(SPFile fileFinal, Hashtable properties, bool resetLookupIDs, bool isDestWebAppClaims)
	{
		if (fileFinal == null)
		{
			return fileFinal;
		}
		SPListItem item = fileFinal.Item;
		string text = properties["ContentType"] as string;
		string strB = item[SPBuiltInFieldId.ContentType] as string;
		if (string.IsNullOrEmpty(text))
		{
			text = properties[SPBuiltInFieldId.ContentType.ToString()] as string;
		}
		if (!string.IsNullOrEmpty(text) && string.Compare(text, strB, StringComparison.OrdinalIgnoreCase) != 0)
		{
			item[SPBuiltInFieldId.ContentType] = text;
		}
		if (properties.ContainsKey("_dlc_KeepDocIdForItems"))
		{
			item.Properties["_dlc_KeepDocIdForItems"] = properties["_dlc_KeepDocIdForItems"];
		}
		item.Properties.Remove(Utility.RouterMarkedRecord);
		foreach (SPField field in item.Fields)
		{
			if ((field.ReadOnlyField && field.FromBaseType) || field.Type == SPFieldType.WorkflowStatus || field.Type == SPFieldType.File || field.Type == SPFieldType.Computed || field.Type == SPFieldType.PageSeparator || field.Id.Equals(SPBuiltInFieldId.MetaInfo) || field is SPFieldLookup { IsDependentLookup: not false })
			{
				continue;
			}
			bool forceClearValue = false;
			object obj = GetFieldValue(field, properties, resetLookupIDs, isDestWebAppClaims, ref forceClearValue);
			if ((field.Type == SPFieldType.Currency || field.Type == SPFieldType.Number) && obj != null)
			{
				object obj2 = obj;
				try
				{
					obj = Convert.ToDouble(obj, item.Web.Locale);
				}
				catch (Exception)
				{
					ULS.SendTraceTag(6944843u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: Fail to convert value to currency/number");
					obj = obj2;
				}
			}
			if (!forceClearValue && (obj == null || string.IsNullOrEmpty(obj.ToString())))
			{
				ULS.SendTraceTag(1731426931u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "Routing Engine: Field {0} was not set because there was no value", field.Title);
				continue;
			}
			try
			{
				item[field.Id] = obj;
				ULS.SendTraceTag(1731426932u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "Routing Engine: Field {0} of type {1} was set with value", field.Title, field.TypeAsString);
			}
			catch (SPException ex2)
			{
				ULS.SendTraceTag(1731426933u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.High, "Routing Engine: Value could not be set for Field type {0}, title: {1}: {2}.", field.TypeAsString, field.Title, ex2.Message);
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(1731426934u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Monitorable, "Routing Engine: Value could not be set for Field Type:{0} Title:{1}: {2}.", field.TypeAsString, field.Title, ex3.Message);
			}
		}
		item.SystemUpdate();
		return item.File;
	}

	private static object GetFieldValue(SPField field, Hashtable properties, bool resetLookupIDs, bool isDestWebAppClaims, ref bool forceClearValue)
	{
		forceClearValue = false;
		if (field == null || properties == null || properties.Count <= 0)
		{
			return null;
		}
		if ((field.InternalName == "_dlc_DocId" || field.InternalName == "_dlc_DocIdUrl") && !properties.ContainsKey(field.InternalName))
		{
			return null;
		}
		object propertyObject = null;
		string key = field.Id.ToString();
		if (properties.ContainsKey(key))
		{
			propertyObject = properties[key];
		}
		else if (properties.ContainsKey(field.InternalName))
		{
			propertyObject = properties[field.InternalName];
		}
		else if (properties.ContainsKey(field.Title))
		{
			propertyObject = properties[field.Title];
		}
		if (propertyObject != null && field.Type == SPFieldType.User && string.IsNullOrEmpty(propertyObject.ToString()))
		{
			forceClearValue = true;
		}
		ResetLookupValue(field.TypeAsString, field.InternalName, isDestWebAppClaims, resetLookupIDs, ref propertyObject);
		return propertyObject;
	}

	private static bool IsFileCheckedOut(SPWeb contextWeb, SPFolder parentFolder, string fileName, SPUser submittingUser, out bool checkedOutToSubmitter)
	{
		bool flag = true;
		checkedOutToSubmitter = false;
		if (parentFolder == null || string.IsNullOrEmpty(fileName) || contextWeb == null)
		{
			return false;
		}
		string strUrl = SPUrlUtility.CombineUrl(parentFolder.ServerRelativeUrl, fileName);
		try
		{
			SPFile file = contextWeb.GetFile(strUrl);
			if (file != null && file.Exists)
			{
				flag = file.CheckOutType != SPFile.SPCheckOutType.None;
				if (flag && submittingUser != null)
				{
					SPUser checkedOutByUser = file.CheckedOutByUser;
					checkedOutToSubmitter = checkedOutByUser != null && checkedOutByUser.ID == submittingUser.ID;
				}
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(1718973497u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "IsFileCheckedOut: User who checked out the file {0} in folder {1} may no longer exist. Version will not be appended. SPException: {2}", fileName, parentFolder.ServerRelativeUrl, ex.Message);
		}
		catch (FileNotFoundException ex2)
		{
			ULS.SendTraceTag(1718973744u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "IsFileCheckedOut: Error accessing file {0} in folder {1}. Version will not be appended. FileNotFound: {2}", fileName, parentFolder.ServerRelativeUrl, ex2.Message);
		}
		catch (ArgumentException ex3)
		{
			ULS.SendTraceTag(1718973745u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "IsFileCheckedOut: Error accessing file {0} in folder {1}. Version will not be appended. Invalid Argument: {2}", fileName, parentFolder.ServerRelativeUrl, ex3.Message);
		}
		return flag;
	}

	internal static bool IsOfficialFileHostLocal(SPOfficialFileHost host, SPWeb contextWeb, SPListItem srcItem, out SPSite hostSite, out SPWeb hostWeb)
	{
		bool flag = false;
		hostSite = null;
		hostWeb = null;
		if (!SPSite.ValidateDomainCompatibility(host.OfficialFileUrl.AbsoluteUri, contextWeb.Url))
		{
			return false;
		}
		try
		{
			hostSite = new SPSite(host.OfficialFileUrl.AbsoluteUri);
			hostWeb = hostSite.OpenWeb();
			flag = EcmDocumentRoutingWeb.IsCurrentUserAllowedToSubmit(hostWeb, srcItem);
		}
		catch (FileNotFoundException)
		{
			flag = false;
		}
		catch (SqlException)
		{
			flag = false;
		}
		finally
		{
			if (!flag)
			{
				if (hostWeb != null)
				{
					hostWeb.Close();
					hostWeb = null;
				}
				if (hostSite != null)
				{
					hostSite.Close();
					hostSite = null;
				}
			}
		}
		return flag;
	}

	internal static SPOfficialFileHost GetMatchingHost(SPSite site, string name)
	{
		ICollection<SPOfficialFileHost> officialFileHosts = Microsoft.Office.DocumentManagement.CommonUtility.GetOfficialFileHosts(site);
		foreach (SPOfficialFileHost item in officialFileHosts)
		{
			if (item.OfficialFileName == name)
			{
				return item;
			}
		}
		return null;
	}

	internal string GetFinalRoutingDestinationFolderUrl(Hashtable properties, out EcmDocumentRouterResultProperties resultProps)
	{
		GetFinalRoutingDestinationFolder(properties, out resultProps);
		if (!resultProps.TargetFound || resultProps.IsExternalRouter)
		{
			return null;
		}
		return parentWeb.Site.MakeFullUrl(resultProps.FolderUrl);
	}

	internal string GetFinalRoutingDestinationFileUrlAsSystem(SPListItem itemToRoute, Hashtable properties, string fileName, out EcmDocumentRouterResultProperties resultProps)
	{
		string finalRoutingDestinationFolderUrl = GetFinalRoutingDestinationFolderUrl(itemToRoute, properties, out resultProps);
		if (string.IsNullOrEmpty(finalRoutingDestinationFolderUrl))
		{
			return null;
		}
		return GetUniqueDestinationUrlForFile(finalRoutingDestinationFolderUrl, fileName);
	}

	internal SPFolder GetFinalRoutingDestinationFolderWithoutCustomRouters(RecordsRepositoryProperty[] rrpProperties, string contentTypeName)
	{
		Hashtable hashtableForRecordsRepositoryProperties = GetHashtableForRecordsRepositoryProperties(rrpProperties, contentTypeName);
		GetFinalRoutingDestinationFolder(hashtableForRecordsRepositoryProperties, out var resultProps);
		if (!resultProps.TargetFound || resultProps.ICustomRouter != null)
		{
			return null;
		}
		return resultProps.FolderFinal;
	}

	public SPFolder GetFinalRoutingDestinationFolder(RecordsRepositoryProperty[] rrpProperties, string contentTypeName)
	{
		Hashtable hashtableForRecordsRepositoryProperties = GetHashtableForRecordsRepositoryProperties(rrpProperties, contentTypeName);
		GetFinalRoutingDestinationFolder(hashtableForRecordsRepositoryProperties, out var resultProps);
		if (!resultProps.TargetFound)
		{
			return null;
		}
		return resultProps.FolderFinal;
	}

	internal void GetFinalRoutingDestinationFolder(Hashtable properties, out EcmDocumentRouterResultProperties resultProps)
	{
		resultProps = new EcmDocumentRouterResultProperties();
		ULS.SendTraceTag(2004449649u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "{0}", "Routing Engine: GetFinalRoutingDestinationFolder invoked");
		if (RoutingRules == null || RoutingRules.Count <= 0)
		{
			ULS.SendTraceTag(1701144880u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: No rules were configured for site {0}", parentWeb.ServerRelativeUrl);
			return;
		}
		SortedDictionary<string, EcmDocumentRouterRule> sortedDictionary = new SortedDictionary<string, EcmDocumentRouterRule>();
		object obj = properties["_ComparableContentTypeName"];
		RoutableContentType routableContentType = null;
		string text = string.Empty;
		if (obj != null)
		{
			text = obj.ToString();
			routableContentType = RoutableContentType.GetFromString(text);
		}
		SPContentType sPContentType = null;
		if (routableContentType != null)
		{
			sPContentType = routableContentType.GetMatchingContentTypeFromWeb(parentWeb);
		}
		if (sPContentType != null && !HasAllRequiredProperties(properties, sPContentType))
		{
			resultProps.Result = DocumentRoutingResultType.MissingRequiredProperties;
			return;
		}
		bool allowUniversalCT = true;
		sortedDictionary = GetSortedRuleList(RoutingRules, text, ref allowUniversalCT);
		foreach (EcmDocumentRouterRule value in sortedDictionary.Values)
		{
			if (value.Enabled && EcmDocumentRouterRuleEvaluator.EvaluateRule(edrWeb, value, allowUniversalCT, properties, resultProps))
			{
				ULS.SendTraceTag(1902537594u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Routing Engine: A rule succeeded, the rule destination is: {0}", resultProps.FolderUrl);
				resultProps.TargetFound = true;
				return;
			}
		}
		resultProps.Result = DocumentRoutingResultType.NoMatchingRules;
		ULS.SendTraceTag(1902537825u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "{0}", "Routing Engine: None of the rules in the set succeeded");
	}

	internal static SortedDictionary<string, EcmDocumentRouterRule> GetSortedRuleList(EcmDocumentRouterRuleCollection rules, string incomingCtName, ref bool allowUniversalCT)
	{
		SortedDictionary<string, EcmDocumentRouterRule> sortedDictionary = new SortedDictionary<string, EcmDocumentRouterRule>();
		for (int i = 0; i < rules.Count; i++)
		{
			EcmDocumentRouterRule ecmDocumentRouterRule = rules[i];
			try
			{
				sortedDictionary.Add(rules[i].Priority + ecmDocumentRouterRule.Name, ecmDocumentRouterRule);
				if (allowUniversalCT && ecmDocumentRouterRule.RoutableSubmittedContentType.Matches(incomingCtName))
				{
					allowUniversalCT = false;
				}
			}
			catch (ArgumentException)
			{
				Guid guid = Guid.NewGuid();
				sortedDictionary.Add(rules[i].Priority + ecmDocumentRouterRule.Name + guid.ToString(), ecmDocumentRouterRule);
				ULS.SendTraceTag(1902537593u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Verbose, "{0}", "Routing Engine: Multiple rules with the same name and priority exist in the set");
			}
		}
		return sortedDictionary;
	}

	internal static bool HasAllRequiredProperties(Hashtable properties, SPContentType ct)
	{
		foreach (SPField field in ct.Fields)
		{
			if (field.Required)
			{
				RoutableField routableField = new RoutableField(field);
				object matchingPropertyIfAny = routableField.GetMatchingPropertyIfAny(properties);
				if (matchingPropertyIfAny == null || string.IsNullOrEmpty(matchingPropertyIfAny.ToString()))
				{
					return false;
				}
			}
		}
		return true;
	}

	internal static void GetHashtableForRecordsRepositoryProperties(RecordsRepositoryProperty[] properties, string contentTypeName, out Hashtable fileMetaData, out Hashtable routingMetaData)
	{
		fileMetaData = new Hashtable();
		routingMetaData = new Hashtable();
		if (properties == null || properties.Length <= 0)
		{
			return;
		}
		SPContentTypeId sPContentTypeId = SPContentTypeId.Empty;
		foreach (RecordsRepositoryProperty recordsRepositoryProperty in properties)
		{
			string text = recordsRepositoryProperty.Name;
			string text2 = string.Empty;
			if (Utility.TryDeserializeFileSubmissionProperty(recordsRepositoryProperty.Name, out var propertyIdentifiers))
			{
				text = propertyIdentifiers[0];
				text2 = propertyIdentifiers[1];
			}
			if (!string.IsNullOrEmpty(text) && !IfFieldPurged(text))
			{
				if (!routingMetaData.ContainsKey(text))
				{
					routingMetaData.Add(text, recordsRepositoryProperty.Value);
				}
				if (!string.IsNullOrEmpty(text2) && !routingMetaData.ContainsKey(text2))
				{
					routingMetaData.Add(text2, recordsRepositoryProperty.Value);
				}
				if (!string.IsNullOrEmpty(recordsRepositoryProperty.DisplayName) && !routingMetaData.ContainsKey(recordsRepositoryProperty.DisplayName))
				{
					routingMetaData.Add(recordsRepositoryProperty.DisplayName, recordsRepositoryProperty.Value);
				}
				if (!string.IsNullOrEmpty(text2) && string.Compare(text2.Trim(), SPBuiltInFieldId.ContentTypeId.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
				{
					sPContentTypeId = new SPContentTypeId(recordsRepositoryProperty.Value);
				}
				object propertyObject = GetPropertyObject(recordsRepositoryProperty.Type, recordsRepositoryProperty.Value);
				if (!fileMetaData.ContainsKey(text))
				{
					fileMetaData.Add(text, propertyObject);
				}
				if (!string.IsNullOrEmpty(recordsRepositoryProperty.DisplayName) && !fileMetaData.ContainsKey(recordsRepositoryProperty.DisplayName))
				{
					fileMetaData.Add(recordsRepositoryProperty.DisplayName, propertyObject);
				}
			}
		}
		if (!routingMetaData.ContainsKey("_ComparableContentTypeName"))
		{
			SPContentTypeId id = ((!sPContentTypeId.Equals(SPContentTypeId.Empty)) ? sPContentTypeId.Parent : SPContentTypeId.Empty);
			RoutableContentType routableContentType = new RoutableContentType(contentTypeName, id);
			routingMetaData.Add("_ComparableContentTypeName", routableContentType.ToString());
		}
	}

	private static bool IfFieldPurged(string propertyName)
	{
		bool result = false;
		if (string.Equals(propertyName, "_dlc_ItemScheduleId", StringComparison.OrdinalIgnoreCase) || string.Equals(propertyName, "_dlc_ItemStageId", StringComparison.OrdinalIgnoreCase) || string.Equals(propertyName, Expiration.ItemRetentionFormulaProperty, StringComparison.OrdinalIgnoreCase) || Hold.HoldRecordProperties.Contains(propertyName))
		{
			result = true;
		}
		return result;
	}

	private static void ResetLookupValue(string propertyType, string internalName, bool isDestWebAppClaims, bool resetUserIds, ref object propertyObject)
	{
		if (propertyObject == null)
		{
			return;
		}
		bool flag = propertyType == "UserMulti" || propertyType == "TaxonomyFieldTypeMulti";
		string fieldValue = propertyObject.ToString();
		switch (propertyType)
		{
		case "User":
		case "UserMulti":
		case "TaxonomyFieldType":
		case "TaxonomyFieldTypeMulti":
		{
			bool flag2 = propertyType == "TaxonomyFieldTypeMulti";
			bool flag3 = propertyType == "TaxonomyFieldType";
			if (resetUserIds || flag2 || flag3)
			{
				if (OfficialFileCore.FieldShouldBeCopied(internalName))
				{
					propertyObject = (flag ? Microsoft.Office.DocumentManagement.CommonUtility.ResetMultiLookupValue(fieldValue, flag2, isDestWebAppClaims) : Microsoft.Office.DocumentManagement.CommonUtility.ResetLookupFieldValue(fieldValue, flag3, isDestWebAppClaims));
				}
				else
				{
					propertyObject = null;
				}
			}
			break;
		}
		}
	}

	private static object GetPropertyObject(string pType, string pValue)
	{
		object result = pValue;
		if (string.IsNullOrEmpty(pType) || string.IsNullOrEmpty(pValue))
		{
			return result;
		}
		switch (pType)
		{
		case "DateTime":
		{
			result = ((!DateTime.TryParse(pValue, DateTimeFormatInfo.InvariantInfo, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeLocal, out var result3)) ? null : result3.ToString("r", DateTimeFormatInfo.InvariantInfo));
			break;
		}
		case "Integer":
		case "Counter":
		case "Number":
		{
			if (int.TryParse(pValue, out var result2))
			{
				result = result2;
			}
			break;
		}
		}
		return result;
	}

	internal static Hashtable GetHashtableForListItemProperties(SPListItem item, bool dropSharePointGroups)
	{
		Hashtable hashtable = new Hashtable();
		object obj = item[SPBuiltInFieldId.ContentType];
		object obj2 = item[SPBuiltInFieldId.ContentTypeId];
		string localNameString = ((obj != null) ? obj.ToString() : string.Empty);
		SPContentTypeId id = ((obj2 != null) ? ((SPContentTypeId)obj2).Parent : SPContentTypeId.Empty);
		RoutableContentType routableContentType = new RoutableContentType(localNameString, id);
		hashtable.Add("_ComparableContentTypeName", routableContentType.ToString());
		foreach (SPField field in item.Fields)
		{
			if (field.Hidden)
			{
				continue;
			}
			RoutableField routableField = new RoutableField(field);
			if (!hashtable.ContainsKey(routableField.Guid))
			{
				object fieldValueAsString = Microsoft.Office.DocumentManagement.CommonUtility.GetFieldValueAsString(item, field, dropSharePointGroups);
				hashtable.Add(routableField.Guid, fieldValueAsString);
				if (!hashtable.ContainsKey(routableField.InternalName))
				{
					hashtable.Add(routableField.InternalName, fieldValueAsString);
				}
			}
		}
		IDictionaryEnumerator enumerator2 = item.Properties.GetEnumerator();
		while (enumerator2.MoveNext())
		{
			if (!hashtable.ContainsKey(enumerator2.Key.ToString()))
			{
				hashtable.Add(enumerator2.Key.ToString(), enumerator2.Value.ToString());
			}
		}
		return hashtable;
	}

	private static void RgofpFromListItem(SPListItem item, SPOfficialFileAction action, ref List<RecordsRepositoryProperty> rgofp)
	{
		if (rgofp == null || rgofp.Count == 0)
		{
			rgofp = SPOfficialFileHost.GetPropertiesForSubmission(item, action, bIncludeAuditHistory: true, false);
		}
		SPContentType parent = item.ContentType.Parent;
		RoutableContentType routableContentType = new RoutableContentType(parent);
		RecordsRepositoryProperty recordsRepositoryProperty = new RecordsRepositoryProperty();
		recordsRepositoryProperty.Name = "_ComparableContentTypeName";
		recordsRepositoryProperty.Value = routableContentType.ToString();
		recordsRepositoryProperty.Type = "String";
		recordsRepositoryProperty.Other = string.Empty;
		rgofp.Add(recordsRepositoryProperty);
	}

	private static string GetUniqueDestinationUrlForFile(string folderUrl, string fileName)
	{
		return CommonUtilities.ConcatUrls(folderUrl, fileName);
	}

	private static OfficialFileResult SendToOfficialFile15(SPListItem item, string fileUrl, SPOfficialFileHost targetHost, Func<Stream> getFileStream, string submitter, Func<Tuple<OfficialFileResult, string>> preHandler, Func<string, Tuple<OfficialFileResult, string>> postHandler, Func<Exception, Tuple<OfficialFileResult, string>> errorHandler, Func<List<RecordsRepositoryProperty>, Tuple<OfficialFileResult, string>> fallbackHandler, out string additionalInfo)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		if (targetHost == null)
		{
			throw new ArgumentNullException("targetHost");
		}
		if (getFileStream == null)
		{
			throw new ArgumentNullException("getFileStream");
		}
		if (preHandler == null)
		{
			throw new ArgumentNullException("preHandler");
		}
		if (postHandler == null)
		{
			throw new ArgumentNullException("postHandler");
		}
		if (errorHandler == null)
		{
			throw new ArgumentNullException("errorHandler");
		}
		if (fallbackHandler == null)
		{
			throw new ArgumentNullException("fallbackHandler");
		}
		OfficialFileResult officialFileResult = OfficialFileResult.UnknownError;
		additionalInfo = null;
		SPWeb web = item.Web;
		List<RecordsRepositoryProperty> rgofp = null;
		bool flag = Utility.GetCachedWebApplicationProperty(web.Site.WebApplication, "UseLocalSendTo", (SPWebApplication webapp, string propertyName) => webapp != null && (Utility.GetWebApplicationFlag(webapp, propertyName) || webapp.Farm.FeatureDefinitions[DlcFeatureIds.SPOMarker] != null));
		if (flag)
		{
			try
			{
				Tuple<OfficialFileResult, string> tuple = preHandler();
				officialFileResult = tuple.Item1;
				additionalInfo = tuple.Item2;
				if (officialFileResult == OfficialFileResult.Success)
				{
					string routedDestination = null;
					officialFileResult = TryRouteFileLocally(targetHost, submitter, item, fileUrl, web, getFileStream, ref rgofp, ref routedDestination, out var customInfo);
					if (officialFileResult == OfficialFileResult.RepositoryNotFound)
					{
						flag = false;
					}
					else
					{
						string arg = OfficialFileCore.StrSubmitResult(officialFileResult, routedDestination, customInfo);
						tuple = postHandler(arg);
						officialFileResult = tuple.Item1;
						additionalInfo = tuple.Item2;
					}
				}
			}
			catch (Exception arg2)
			{
				Tuple<OfficialFileResult, string> tuple = errorHandler(arg2);
				officialFileResult = tuple.Item1;
				additionalInfo = tuple.Item2;
			}
		}
		if (!flag)
		{
			Tuple<OfficialFileResult, string> tuple = fallbackHandler(rgofp);
			officialFileResult = tuple.Item1;
			additionalInfo = tuple.Item2;
		}
		switch (officialFileResult)
		{
		case OfficialFileResult.Success:
			ULS.SendTraceTag(4035522u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Successfully sent file {0}.", fileUrl);
			break;
		case OfficialFileResult.FileRejected:
		case OfficialFileResult.UnknownError:
		case OfficialFileResult.FileMoveFailed:
		case OfficialFileResult.ReplaceLinkFailed:
			ULS.SendTraceTag(4035523u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Failed to send file {0}.", fileUrl);
			break;
		}
		return officialFileResult;
	}

	internal static OfficialFileResult SubmitFile15(SPFile file, SPOfficialFileHost targetHost, SPOfficialFileSubmissionMode submissionMode, string submitter, out string additionalInfo)
	{
		if (file == null)
		{
			throw new ArgumentNullException("file");
		}
		if (targetHost == null)
		{
			throw new ArgumentNullException("targetHost");
		}
		Stream fileContentStream = null;
		try
		{
			ULS.SendTraceTag(4035524u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Sending file {0}.", file.Url);
			return SendToOfficialFile15(file.Item, file.ServerRelativeUrl, targetHost, delegate
			{
				fileContentStream = file.OpenBinaryStream();
				return fileContentStream;
			}, submitter, delegate
			{
				string strAdditionalInfo;
				OfficialFileResult item = targetHost.PrepareForSubmission(file, submissionMode, out strAdditionalInfo);
				return new Tuple<OfficialFileResult, string>(item, strAdditionalInfo);
			}, delegate(string resultXmlFragment)
			{
				string strAdditionalInfo;
				OfficialFileResult item = targetHost.RunStandardPostProcessing(file, submissionMode, submitter, resultXmlFragment, out strAdditionalInfo);
				return new Tuple<OfficialFileResult, string>(item, strAdditionalInfo);
			}, delegate(Exception e)
			{
				ULS.SendTraceTag(1344269u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "Local submission failed for file {0}. Exception:\n{1}", file.ServerRelativeUrl, e.ToString());
				return new Tuple<OfficialFileResult, string>(OfficialFileResult.UnknownError, null);
			}, delegate
			{
				string additionalInformation;
				OfficialFileResult item = file.SendToOfficialFile(string.Empty, targetHost, submitter, submissionMode, out additionalInformation);
				return new Tuple<OfficialFileResult, string>(item, additionalInformation);
			}, out additionalInfo);
		}
		finally
		{
			if (fileContentStream != null)
			{
				fileContentStream.Close();
				fileContentStream = null;
			}
		}
	}

	internal static OfficialFileResult SubmitDocset15(DocumentSet docset, SPOfficialFileHost targetHost, SPOfficialFileSubmissionMode submissionMode, string submitter, out string additionalInfo)
	{
		if (docset == null)
		{
			throw new ArgumentNullException("docset");
		}
		if (targetHost == null)
		{
			throw new ArgumentNullException("targetHost");
		}
		Stream contentStream = null;
		try
		{
			SPListItem item = docset.Item;
			uint maxDocSetSizeMB = (uint)item.Web.Site.WebApplication.MaximumFileSize;
			ULS.SendTraceTag(4035525u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Medium, "Sending document set item {0}.", docset.Item.Url);
			return SendToOfficialFile15(item, docset.SubmissionServerRelativeUrl, targetHost, delegate
			{
				contentStream = docset.ExportInternal(maxDocSetSizeMB);
				return contentStream;
			}, submitter, () => DocumentSet.PrepareForSubmission(targetHost), delegate(string resultXmlFragment)
			{
				XmlDocument xmlDocument = new XmlDocument();
				Microsoft.Office.DocumentManagement.CommonUtility.LoadXmlString(xmlDocument, "<root>" + resultXmlFragment + "</root>");
				string strTempAdditionalInfo;
				OfficialFileResult item2 = docset.HandleSubmissionPostProcessing(xmlDocument, targetHost, submissionMode, submitter, out strTempAdditionalInfo);
				return new Tuple<OfficialFileResult, string>(item2, strTempAdditionalInfo);
			}, (Exception e) => docset.HandleSubmissionError(e), delegate(List<RecordsRepositoryProperty> rgofp)
			{
				string strAdditionalInfo;
				OfficialFileResult item2 = docset.SendToOfficialFile(targetHost, submissionMode, submitter, string.Empty, rgofp, out strAdditionalInfo);
				return new Tuple<OfficialFileResult, string>(item2, strAdditionalInfo);
			}, out additionalInfo);
		}
		finally
		{
			if (contentStream != null)
			{
				contentStream.Close();
				contentStream = null;
			}
		}
	}
}
