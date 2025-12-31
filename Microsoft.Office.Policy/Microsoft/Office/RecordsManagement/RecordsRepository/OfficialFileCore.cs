using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.DocumentManagement.DocumentSets;
using Microsoft.Office.RecordsManagement.Controls;
using Microsoft.Office.RecordsManagement.Holds;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.RecordsRepository;

/// <summary>Used to submit files to a Records Repository.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class OfficialFileCore
{
	private const string strCustomProcessingResult = "CustomProcessingResult";

	private const string s_strWebPropEditRoleID = "RemoteSiteEditRoleID";

	private const string strXmlSubmissionRoot = "RecordsRepositorySubmission";

	private const string strXmlRecordRouting = "RecordRouting";

	private const string strXmlSourceUrl = "SourceUrl";

	private const string strXmlUserLoginName = "UserLoginName";

	private const string strXmlPropertiesRoot = "Properties";

	private const string strXmlPropertiesProperty = "Property";

	private const string strXmlPropertiesName = "Name";

	private const string strXmlPropertiesValue = "Value";

	private const string strXmlPropertiesType = "Type";

	private const string strXmlPropertiesOther = "Other";

	private const string strXmlContentType = "ContentType";

	private const string strResultXmlResult = "ResultCode";

	private const string strResultXmlUrl = "ResultUrl";

	private const string strResultXmlAdditionalInformation = "AdditionalInformation";

	internal static string CustomContentType => "OfficialFileCustomType";

	public static string CustomProcessingResult => "CustomProcessingResult";

	private OfficialFileCore()
	{
	}

	public static OfficialFileResult SubmitFile(SPWeb web, byte[] fileToSubmit, RecordsRepositoryProperty[] properties, string strRecordSeries, string strSourceUrl, string strUserName, bool fViaSMTP, out string strResultInfo)
	{
		string strCustomInfo = null;
		return SubmitFile(web, fileToSubmit, properties, strRecordSeries, strSourceUrl, strUserName, fViaSMTP, out strResultInfo, out strCustomInfo);
	}

	public static OfficialFileResult SubmitFile(SPWeb web, byte[] fileToSubmit, RecordsRepositoryProperty[] properties, string strRecordSeries, string strSourceUrl, string strUserName, bool fViaSMTP, out string strResultInfo, out string strCustomInfo)
	{
		using MemoryStream fileToSubmit2 = new MemoryStream(fileToSubmit, writable: false);
		return SubmitFileCore(web, fileToSubmit2, null, properties, strRecordSeries, strSourceUrl, strUserName, fViaSMTP, out strResultInfo, out strCustomInfo);
	}

	internal static OfficialFileResult SubmitFileCore(SPWeb web, Stream fileToSubmit, SPListItem itemToSubmit, RecordsRepositoryProperty[] properties, string strRecordSeries, string strSourceUrl, string strUserName, bool fViaSMTP, out string strResultInfo, out string strCustomInfo)
	{
		string strResultInfo2 = string.Empty;
		string strCustomInfo2 = string.Empty;
		OfficialFileResult result2 = OfficialFileResult.UnknownError;
		bool clawRoute = false;
		strCustomInfo = null;
		if (web == null || fileToSubmit == null || properties == null || string.IsNullOrEmpty(strSourceUrl))
		{
			strResultInfo = null;
			return OfficialFileResult.InvalidArgument;
		}
		OfficialFileResult ofr = OfficialFileResult.UnknownError;
		string strCustomInfoReturned = null;
		string strResult = null;
		if (!EcmDocumentRoutingWeb.IsCurrentUserAllowedToSubmit(web, itemToSubmit))
		{
			strResultInfo = null;
			return OfficialFileResult.NotFound;
		}
		string sourceFileName = Path.GetFileName(strSourceUrl);
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			SPSite site = null;
			SPWeb webSelf = null;
			Hashtable fileMetaData = null;
			Hashtable routingMetaData = null;
			try
			{
				site = new SPSite(web.Site.ID);
				webSelf = site.OpenWeb(web.ID);
				webSelf.AllowUnsafeUpdates = true;
				EcmDocumentRoutingWeb routingWeb = new EcmDocumentRoutingWeb(webSelf);
				if (!routingWeb.IsRoutingEnabled || routingWeb.Router == null)
				{
					ofr = OfficialFileResult.InvalidRouterConfiguration;
				}
				else
				{
					if (string.IsNullOrEmpty(strUserName) && !string.IsNullOrEmpty(routingWeb.RouterOwners))
					{
						strUserName = routingWeb.RouterOwners.Split(',')[0];
					}
					string text = ((string.IsNullOrEmpty(strUserName) || strUserName == "SHAREPOINT\\system") ? web.CurrentUser.LoginName : strUserName);
					bool flag = SPClaimProviderManager.IsEncodedClaim(text);
					string convertedSubmitter = text;
					if (text != "SHAREPOINT\\system")
					{
						if (site.WebApplication.UseClaimsAuthentication)
						{
							if (!flag)
							{
								convertedSubmitter = SPClaimProviderManager.Local.ConvertIdentifierToClaim(text, SPIdentifierTypes.WindowsSamAccountName).ToEncodedString();
							}
						}
						else if (flag)
						{
							convertedSubmitter = SPClaimProviderManager.Local.ConvertClaimToIdentifier(text);
						}
					}
					SeparateProperties(properties, out var _, out var strContentType, out var rgofpCustom);
					ExtractKnownCustomProperties(rgofpCustom, out var bCopy, out var bIsDocSet);
					if (string.IsNullOrEmpty(strContentType))
					{
						strContentType = strRecordSeries;
					}
					EcmDocumentRouter.GetHashtableForRecordsRepositoryProperties(properties, strContentType, out fileMetaData, out routingMetaData);
					EcmDocumentRouterResultProperties resultProps = new EcmDocumentRouterResultProperties();
					string empty = string.Empty;
					try
					{
						empty = routingWeb.Router.GetFinalRoutingDestinationFolderUrl(routingMetaData, out resultProps);
					}
					catch (DirectoryNotFoundException ex)
					{
						ULS.SendTraceTag(1681352055u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "There is no folder {0} in site {1}", ex.Message, webSelf.ServerRelativeUrl);
						empty = string.Empty;
					}
					bool isCustomRouter = false;
					if (resultProps.ICustomRouter != null)
					{
						resultProps.Result = DocumentRoutingResultType.NoMatchingRules;
						isCustomRouter = true;
					}
					if (!isCustomRouter && resultProps.IsExternalRouter)
					{
						SPOfficialFileHost matchingHost = EcmDocumentRouter.GetMatchingHost(webSelf.Site, resultProps.ExternalRouterName);
						if (EcmDocumentRouter.IsOfficialFileHostLocal(matchingHost, webSelf, itemToSubmit, out var _, out var hostWeb) && hostWeb.ID != webSelf.ID)
						{
							result2 = SubmitFileCore(hostWeb, fileToSubmit, itemToSubmit, properties, strRecordSeries, strSourceUrl, convertedSubmitter, fViaSMTP, out strResultInfo2, out strCustomInfo2);
							clawRoute = true;
						}
					}
					if (!clawRoute)
					{
						if (bIsDocSet || isCustomRouter || !resultProps.TargetFound || string.IsNullOrEmpty(empty))
						{
							resultProps.FolderFinal = routingWeb.DropOffZone.RootFolder;
							empty = site.MakeFullUrl(resultProps.FolderFinal.ServerRelativeUrl);
						}
						if (string.IsNullOrEmpty(empty))
						{
							ofr = OfficialFileResult.InvalidRouterConfiguration;
						}
						else if (strSourceUrl.EndsWith(SPUrlUtility.CombineUrl(empty, sourceFileName), StringComparison.OrdinalIgnoreCase))
						{
							ofr = OfficialFileResult.FileExists;
						}
						else
						{
							bool bIsDropOffZone = empty.StartsWith(routingWeb.DropOffZoneUrl, StringComparison.OrdinalIgnoreCase);
							CmsSecurityUtilities.RunWithAllowUnsafeUpdates(webSelf, delegate
							{
								SPListItem itemFinal = null;
								if (resultProps.IsRoutedByAlias)
								{
									fileMetaData["ContentTypeId"] = resultProps.TargetContentType.ID;
								}
								SaveFileToFinalLocation(webSelf, routingWeb.Router, resultProps, fileToSubmit, fileMetaData, strSourceUrl, convertedSubmitter, bCopy, bIsDocSet, bIsDropOffZone, out itemFinal);
								if (itemFinal != null)
								{
									strCustomInfoReturned = DoCustomProcessing(itemFinal, bIsDropOffZone, rgofpCustom);
									if (routingWeb.SaveAuditLogs)
									{
										SaveMetadata(properties, itemFinal, convertedSubmitter, bIsDropOffZone, strContentType);
									}
									string docIdFromListItem = DocumentId.GetDocIdFromListItem(itemFinal);
									strResult = (string.IsNullOrEmpty(docIdFromListItem) ? string.Empty : DocumentId.GetUrlWithHint(itemFinal, docIdFromListItem));
									if (string.IsNullOrEmpty(strResult))
									{
										strResult = site.MakeFullUrl(SPUrlUtility.CombineUrl(web.ServerRelativeUrl, itemFinal.Url));
									}
									if (resultProps.Result == DocumentRoutingResultType.MissingRequiredProperties || resultProps.Result == DocumentRoutingResultType.NoMatchingRules)
									{
										if (resultProps.Result == DocumentRoutingResultType.MissingRequiredProperties)
										{
											ULS.SendTraceTag(1714959481u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Routing: Document {0} was not routed because it was missing properties", itemFinal.Url);
										}
										else if (isCustomRouter)
										{
											ULS.SendTraceTag(1731426928u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Routing: Document {0} will be held in the drop off library of {1} until the required custom router action is taken.", itemFinal.Url, webSelf.ServerRelativeUrl);
										}
										else
										{
											ULS.SendTraceTag(1714959482u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Routing: Document {0} was not routed because none of the existing rules in {1} match properties of the document", itemFinal.Url, webSelf.ServerRelativeUrl);
										}
										ofr = OfficialFileResult.MoreInformation;
										string text2 = site.MakeFullUrl(SPUrlUtility.CombineUrl(web.ServerRelativeUrl, itemFinal.Url));
										string linkUrl = ((bCopy || text2 == strResult) ? string.Empty : strResult);
										strResult = site.MakeFullUrl(RouteFileButton.GetRedirectToMessagePage(web, isCustomRouter ? "NoRulesMatched" : "MissingProps", text2, linkUrl, itemFinal.ID.ToString(NumberFormatInfo.InvariantInfo), null, resultProps.FolderFinal.Url, skipV4Check: true, bIsDocSet));
										try
										{
											ApplyEditPermissions(itemFinal, convertedSubmitter, webSelf, routingWeb.RouterOwners);
											return;
										}
										catch (SPException)
										{
											ULS.SendTraceTag(1647928695u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Routing: Could not add the current user to the destination web.  Web URL: {0}, User Name: {1}, item URL: {2}", webSelf.ServerRelativeUrl, convertedSubmitter, itemFinal.Url);
											return;
										}
									}
									ofr = OfficialFileResult.Success;
								}
							});
						}
					}
				}
			}
			finally
			{
				if (webSelf != null)
				{
					webSelf.Close();
				}
				if (site != null)
				{
					site.Close();
				}
			}
		});
		if (clawRoute)
		{
			strCustomInfo = strCustomInfo2;
			strResultInfo = strResultInfo2;
			return result2;
		}
		if (ofr == OfficialFileResult.Success)
		{
			strCustomInfo = strCustomInfoReturned;
		}
		strResultInfo = strResult;
		return ofr;
	}

	internal static bool IsCustomProcessingRequired(Hashtable itemProps, out RecordsRepositoryProperty[] arrCustomProperties)
	{
		arrCustomProperties = null;
		List<RecordsRepositoryProperty> list = new List<RecordsRepositoryProperty>();
		bool result = false;
		try
		{
			string text = (string)itemProps[Hold.SubmitFileHoldUrlPropertyName];
			RecordsRepositoryProperty recordsRepositoryProperty;
			if (!string.IsNullOrEmpty(text))
			{
				recordsRepositoryProperty = new RecordsRepositoryProperty();
				recordsRepositoryProperty.Name = Hold.SubmitFileHoldUrlPropertyName;
				recordsRepositoryProperty.Value = text;
				list.Add(recordsRepositoryProperty);
			}
			string text2 = (string)itemProps[Hold.SubmitFileHoldCommentPropertyName];
			if (!string.IsNullOrEmpty(text2))
			{
				recordsRepositoryProperty = new RecordsRepositoryProperty();
				recordsRepositoryProperty.Name = Hold.SubmitFileHoldCommentPropertyName;
				recordsRepositoryProperty.Value = text2;
				list.Add(recordsRepositoryProperty);
			}
			string text3 = (string)itemProps[Hold.SubmitFileHoldIdPropertyName];
			if (!string.IsNullOrEmpty(text3))
			{
				recordsRepositoryProperty = new RecordsRepositoryProperty();
				recordsRepositoryProperty.Name = Hold.SubmitFileHoldIdPropertyName;
				recordsRepositoryProperty.Value = text3;
				list.Add(recordsRepositoryProperty);
			}
			string text4 = (string)itemProps[Hold.SubmitFileHoldSearchQuery];
			recordsRepositoryProperty = new RecordsRepositoryProperty();
			recordsRepositoryProperty.Name = Hold.SubmitFileHoldSearchQuery;
			recordsRepositoryProperty.Value = text4;
			list.Add(recordsRepositoryProperty);
			string text5 = (string)itemProps[Hold.SubmitFileHoldSearchContextUrl];
			if (!string.IsNullOrEmpty(text5))
			{
				recordsRepositoryProperty = new RecordsRepositoryProperty();
				recordsRepositoryProperty.Name = Hold.SubmitFileHoldSearchContextUrl;
				recordsRepositoryProperty.Value = text5;
				list.Add(recordsRepositoryProperty);
			}
			arrCustomProperties = list.ToArray();
			result = arrCustomProperties != null && arrCustomProperties.Length > 0;
			ULS.SendTraceTag(1650669415u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.Verbose, "Required custom properties obtained are as follows: hold url:{0}, hold comments:{1}, hold id:{2}, search query {3}, Search Context : {4}", text, text2, text3, text4, text5);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1650669416u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.High, "Error processing the hold properties. Exception : {0}", ex.Message);
		}
		return result;
	}

	internal static string DoCustomProcessing(SPListItem item, bool bInDropOffZone, RecordsRepositoryProperty[] customProperties)
	{
		string text = null;
		string text2 = null;
		string text3 = null;
		string text4 = null;
		string text5 = null;
		int result = -1;
		string empty = string.Empty;
		StringBuilder stringBuilder = new StringBuilder();
		int num = 0;
		if (item == null || customProperties == null)
		{
			return empty;
		}
		for (int i = 0; i < customProperties.Length; i++)
		{
			if (customProperties[i].Name.Equals(Hold.SubmitFileHoldUrlPropertyName, StringComparison.Ordinal))
			{
				text = customProperties[i].Value;
				if (!string.IsNullOrEmpty(text))
				{
					num++;
				}
			}
			if (customProperties[i].Name.Equals(Hold.SubmitFileHoldCommentPropertyName, StringComparison.Ordinal))
			{
				text2 = customProperties[i].Value;
				if (text2 != null)
				{
					num++;
				}
			}
			if (customProperties[i].Name.Equals(Hold.SubmitFileHoldIdPropertyName, StringComparison.Ordinal))
			{
				text5 = customProperties[i].Value;
				if (int.TryParse(text5, out result))
				{
					num++;
				}
			}
			if (customProperties[i].Name.Equals(Hold.SubmitFileHoldSearchQuery, StringComparison.Ordinal))
			{
				text3 = customProperties[i].Value;
				num++;
			}
			if (customProperties[i].Name.Equals(Hold.SubmitFileHoldSearchContextUrl, StringComparison.Ordinal))
			{
				text4 = customProperties[i].Value;
				num++;
			}
		}
		if (num == Hold.NumHoldCustomProcessingArgs)
		{
			Hold.HoldProcessingResult holdProcessingResult = Hold.HoldProcessingResult.Failure;
			try
			{
				if (!bInDropOffZone)
				{
					SetHold(text, result, item, text2, text3, text4);
					holdProcessingResult = Hold.HoldProcessingResult.Success;
				}
				else
				{
					item.Properties[Hold.SubmitFileHoldUrlPropertyName] = text;
					item.Properties[Hold.SubmitFileHoldCommentPropertyName] = text2;
					item.Properties[Hold.SubmitFileHoldIdPropertyName] = text5;
					item.Properties[Hold.SubmitFileHoldSearchQuery] = text3;
					item.Properties[Hold.SubmitFileHoldSearchContextUrl] = text4;
					holdProcessingResult = Hold.HoldProcessingResult.InDropOffZone;
				}
			}
			catch (AlreadyOnHoldException)
			{
				holdProcessingResult = Hold.HoldProcessingResult.Success;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(946501239u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.High, "Error processing the hold properties. Exception : {0}", ex2.Message);
			}
			Utility.StringNodeNameValue(stringBuilder, Hold.SubmitFileHoldResult, holdProcessingResult.ToString());
		}
		else
		{
			ULS.SendTraceTag(1650669417u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.Verbose, "Required custom properties not present at this time.");
		}
		return stringBuilder.ToString();
	}

	internal static void ApplyEditPermissions(SPListItem itemEdit, SPRoleAssignment currentUserRole, SPWeb web, string commaSeparatedRouterOwners)
	{
		if (itemEdit == null || web == null)
		{
			return;
		}
		SPRoleDefinition byType = web.RoleDefinitions.GetByType(SPRoleType.Contributor);
		if (currentUserRole != null)
		{
			Utility.SetSecurablePermissions(itemEdit, currentUserRole, byType, inheritPerms: false);
		}
		if (string.IsNullOrEmpty(commaSeparatedRouterOwners))
		{
			return;
		}
		SPRoleDefinition byType2 = web.RoleDefinitions.GetByType(SPRoleType.Administrator);
		string[] array = commaSeparatedRouterOwners.Split(',');
		string[] array2 = array;
		foreach (string text in array2)
		{
			try
			{
				try
				{
					SPUserInfo sPUserInfo = Utility.UserInfoFromLoginName(text, web, resolveUser: false);
					SPRoleAssignment spra = new SPRoleAssignment(sPUserInfo.LoginName, sPUserInfo.Email, sPUserInfo.Name, sPUserInfo.Notes);
					Utility.SetSecurablePermissions(itemEdit, spra, byType2, inheritPerms: false);
				}
				catch (SPException ex)
				{
					ULS.SendTraceTag(1718973495u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.Verbose, "Trying to get {0} as a group: {1}", text, ex.Message);
					SPGroup principal = web.SiteGroups[text];
					SPRoleAssignment spra2 = new SPRoleAssignment(principal);
					Utility.SetSecurablePermissions(itemEdit, spra2, byType2, inheritPerms: false);
				}
			}
			catch (SPException ex2)
			{
				ULS.SendTraceTag(1718973496u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.Verbose, "User/Group {0} does not exist in web {1}: {2}", text, web.Url, ex2.Message);
			}
		}
	}

	private static void SetHold(string holdItem, int holdId, SPListItem item, string comments, string strSearchQuery, string strSearchContextUrl)
	{
		using SPSite sPSite = new SPSite(holdItem);
		using SPWeb sPWeb = sPSite.OpenWeb();
		SPList list = sPWeb.GetList(holdItem);
		SPListItem itemById = list.GetItemById(holdId);
		Hold.SetHold(item, itemById, comments);
		if (!string.IsNullOrEmpty(strSearchQuery))
		{
			Hold.AddSearchQueryToHold(itemById, strSearchQuery, strSearchContextUrl, DateTime.Now);
		}
	}

	public static OfficialFileResult SubmitFile(SPWeb web, byte[] fileToSubmit, RecordsRepositoryProperty[] properties, string recordSeries, string sourceUrl, out string strResultInfo)
	{
		return SubmitFile(web, fileToSubmit, properties, recordSeries, sourceUrl, null, fViaSMTP: true, out strResultInfo);
	}

	private static void SeparateProperties(RecordsRepositoryProperty[] rgofpIn, out RecordsRepositoryProperty[] rgofpOut, out string strContentType, out RecordsRepositoryProperty[] rgofpCustom)
	{
		strContentType = null;
		string text = string.Empty;
		List<RecordsRepositoryProperty> list = new List<RecordsRepositoryProperty>();
		rgofpOut = null;
		rgofpCustom = null;
		if (rgofpIn == null || rgofpIn.Length <= 0)
		{
			return;
		}
		bool flag = false;
		ArrayList arrayList = new ArrayList();
		string empty = string.Empty;
		for (int i = 0; i < rgofpIn.Length; i++)
		{
			empty = rgofpIn[i].Name;
			if (Utility.TryDeserializeFileSubmissionProperty(rgofpIn[i].Name, out var propertyIdentifiers))
			{
				empty = propertyIdentifiers[0];
			}
			switch (empty)
			{
			case "ContentType":
				if (!flag)
				{
					strContentType = rgofpIn[i].Value;
				}
				break;
			case "_ComparableContentTypeName":
				strContentType = rgofpIn[i].Value;
				flag = true;
				break;
			}
			if (string.Compare(rgofpIn[i].Name, RouterFieldNames.RoutingExistingProperties, StringComparison.OrdinalIgnoreCase) == 0)
			{
				text = rgofpIn[i].Value;
			}
			if (rgofpIn[i].Type.Equals(CustomContentType, StringComparison.Ordinal))
			{
				list.Add(rgofpIn[i]);
			}
			else
			{
				arrayList.Add(rgofpIn[i]);
			}
		}
		if (!string.IsNullOrEmpty(text))
		{
			EcmDocumentRouterPropagatedProperties ecmDocumentRouterPropagatedProperties = new EcmDocumentRouterPropagatedProperties(text);
			RecordsRepositoryProperty[] properties = ecmDocumentRouterPropagatedProperties.Properties;
			foreach (RecordsRepositoryProperty item in properties)
			{
				list.Add(item);
			}
		}
		rgofpOut = (RecordsRepositoryProperty[])arrayList.ToArray(typeof(RecordsRepositoryProperty));
		if (list.Count != 0)
		{
			rgofpCustom = list.ToArray();
		}
		else
		{
			rgofpCustom = null;
		}
	}

	private static void ExtractKnownCustomProperties(RecordsRepositoryProperty[] customProps, out bool bCopy, out bool bIsDocSet)
	{
		bCopy = true;
		bIsDocSet = false;
		if (customProps == null || customProps.Length <= 0)
		{
			return;
		}
		for (int i = 0; i < customProps.Length; i++)
		{
			switch (customProps[i].Name)
			{
			case "OfficialFileAction":
				bCopy = false;
				break;
			case "_ecm_IsDocSet":
				bIsDocSet = true;
				break;
			}
		}
	}

	private static void SaveFileToFinalLocation(SPWeb web, EcmDocumentRouter router, EcmDocumentRouterResultProperties resultProps, Stream rgbFile, Hashtable fileMetaData, string strSourceUrl, string strUserName, bool bCopy, bool bIsDocSet, bool bIsDropOffZone, out SPListItem itemFinal)
	{
		itemFinal = null;
		if (resultProps == null || resultProps.FolderFinal == null)
		{
			return;
		}
		bool flag = false;
		bool flag2 = fileMetaData?.ContainsKey("_dlc_DocId") ?? false;
		SPFolder folderFinal = resultProps.FolderFinal;
		string serverRelativeUrl = folderFinal.ServerRelativeUrl;
		SPFile fileFinal = null;
		try
		{
			string fileName = Path.GetFileName(strSourceUrl);
			if (string.IsNullOrEmpty(fileName))
			{
				return;
			}
			if (bCopy && flag2)
			{
				fileMetaData.Remove("_dlc_DocId");
				fileMetaData.Remove("_dlc_DocIdUrl");
				flag2 = false;
			}
			else
			{
				fileMetaData["_dlc_DocIdPersistId"] = bool.TrueString;
				fileMetaData["_dlc_DocIdIsMove"] = bool.TrueString;
			}
			SPUser sPUser;
			try
			{
				SPUserInfo spui = Utility.UserInfoFromLoginName(strUserName, web, resolveUser: true);
				sPUser = EnsureUserOnWeb(web, spui);
			}
			catch (SPException)
			{
				sPUser = web.CurrentUser;
			}
			if (sPUser == null)
			{
				sPUser = web.CurrentUser;
			}
			if (bIsDocSet && !bIsDropOffZone)
			{
				string text = MakeUniqueName(fileName, folderFinal, web, bIsDocSet, 100);
				if (string.IsNullOrEmpty(text))
				{
					ULS.SendTraceTag(913664049u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.High, "Could not find a unique file name. A File named {0} already exists in target folder {1}", fileName, serverRelativeUrl);
					return;
				}
				fileFinal = folderFinal.Files.Add(text, rgbFile, fileMetaData, sPUser, sPUser, DateTime.Now, DateTime.Now, string.Empty, overwrite: false);
				string fileNameWithoutExtension = Path.GetFileNameWithoutExtension(text);
				SPFolder folder = web.GetFolder(SPUrlUtility.CombineUrl(serverRelativeUrl, fileNameWithoutExtension));
				if (folder != null && folder.Exists)
				{
					itemFinal = folder.Item;
					flag = true;
				}
				else
				{
					ULS.SendTraceTag(1651404345u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.Unexpected, "OfficialFile: DocSet {0} was not saved at router location {1}. Serialized file did not expand.", strSourceUrl, serverRelativeUrl);
				}
				return;
			}
			if (bIsDocSet && bIsDropOffZone)
			{
				if (resultProps.TargetContentType == null)
				{
					object obj = fileMetaData["ContentType"];
					if (obj != null)
					{
						RoutableContentType docSetCTBestMatchForRouting = router.edrWeb.GetDocSetCTBestMatchForRouting(obj.ToString());
						if (docSetCTBestMatchForRouting != null)
						{
							resultProps.TargetContentType = docSetCTBestMatchForRouting;
						}
					}
				}
				SPContentType matchingContentTypeFromWeb = resultProps.TargetContentType.GetMatchingContentTypeFromWeb(web);
				SPContentType sPContentType = DocumentSet.GetShadowFromDocSetContentType(web, matchingContentTypeFromWeb);
				if (sPContentType == null)
				{
					sPContentType = DocumentSet.CreateDocSetShadowContentType(web, matchingContentTypeFromWeb);
				}
				fileMetaData["ContentType"] = sPContentType.Name;
				resultProps.TargetContentType = RoutableContentType.GetFromString(sPContentType.Name);
				if (!bCopy)
				{
					fileMetaData["_dlc_KeepDocIdForItems"] = bool.TrueString;
				}
			}
			bool resetLookupIDs = true;
			if (router.SaveFileToFinalLocation(web, resultProps, strSourceUrl, fileMetaData, rgbFile, sPUser, sPUser, DateTime.UtcNow, DateTime.UtcNow, string.Empty, 100, resetLookupIDs, out fileFinal))
			{
				itemFinal = fileFinal.Item;
				flag = true;
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(858863974u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.Unexpected, "OfficialFile: File {0} was not saved at router location {1}. Exception {2} thrown at: {3}", strSourceUrl, serverRelativeUrl, ex2.Message, ex2.StackTrace);
		}
		finally
		{
			if (itemFinal != null && !flag)
			{
				TryDeleteItem(itemFinal);
				itemFinal = null;
			}
		}
	}

	private static SPUser EnsureUserOnWeb(SPWeb web, SPUserInfo spui)
	{
		SPUser sPUser = null;
		SPWeb sPWeb = null;
		sPWeb = web.FirstUniqueAncestorWeb;
		if (sPWeb == null)
		{
			ULS.SendTraceTag(1731213107u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.High, "Failed to get unique ancestor web for web: {0}", web.Url);
		}
		else
		{
			try
			{
				sPUser = sPWeb.AllUsers[spui.LoginName];
			}
			catch (SPException)
			{
				ULS.SendTraceTag(963929714u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.Medium, "User {0} did not already exist in web; adding user now", spui.LoginName);
			}
			if (sPUser == null)
			{
				sPWeb.AllUsers.Add(spui.LoginName, spui.Email, spui.Name, spui.Notes);
				sPUser = sPWeb.AllUsers[spui.LoginName];
			}
		}
		if (sPUser != null)
		{
			ULS.SendTraceTag(963929715u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.Verbose, "Successfully retrieved user {0}", sPUser.ID);
		}
		return sPUser;
	}

	private static void ApplyEditPermissions(SPListItem itemEdit, string strUserLoginName, SPWeb web, string commaSeparatedRouterOwners)
	{
		SPRoleAssignment currentUserRole = null;
		if (strUserLoginName != "SHAREPOINT\\system")
		{
			SPUserInfo sPUserInfo = Utility.UserInfoFromLoginName(strUserLoginName, web, resolveUser: false);
			currentUserRole = new SPRoleAssignment(sPUserInfo.LoginName, sPUserInfo.Email, sPUserInfo.Name, sPUserInfo.Notes);
		}
		ApplyEditPermissions(itemEdit, currentUserRole, web, commaSeparatedRouterOwners);
	}

	internal static string MakeUniqueName(string fileName, SPFolder targetFolder, SPWeb parentWeb, bool bIsDocSet, int trialCount)
	{
		string extension = Path.GetExtension(fileName);
		string text = Path.GetFileNameWithoutExtension(fileName);
		string url = targetFolder.Url;
		if (text.Length + extension.Length + UniqueExtension.Length >= 128)
		{
			text = text.Substring(0, 128 - extension.Length - UniqueExtension.Length - 1);
		}
		string empty = string.Empty;
		string text2 = (bIsDocSet ? text : fileName);
		int num = 0;
		if (!bIsDocSet)
		{
			empty = UniqueExtension.GetUniqueExtension();
			text2 = text + empty + extension;
			num = 1;
		}
		while (++num <= trialCount)
		{
			if (bIsDocSet)
			{
				SPFolder folder = parentWeb.GetFolder(SPUrlUtility.CombineUrl(url, text2));
				if (folder == null || !folder.Exists)
				{
					text2 += extension;
					break;
				}
				empty = UniqueExtension.GetUniqueExtension();
				text2 = text + empty;
			}
			else
			{
				SPFile file = parentWeb.GetFile(SPUrlUtility.CombineUrl(url, text2));
				if (file == null || !file.Exists)
				{
					break;
				}
				empty = UniqueExtension.GetUniqueExtension();
				text2 = text + empty + extension;
			}
		}
		return text2;
	}

	internal static bool SaveOriginalPropertiesAfterRouting(SPListItem originalItem, SPListItem finalItem, SPUser originalUser)
	{
		bool result = false;
		if (originalItem != null && originalItem.Properties[RouterFieldNames.RoutingExistingProperties] is string value)
		{
			RecordsRepositoryProperty[] array = new RecordsRepositoryProperty[1]
			{
				new RecordsRepositoryProperty()
			};
			array[0].Value = value;
			array[0].Name = EcmDocumentRouter.PropagatedPropertiesXmlKey;
			string strUserLoginName = ((originalUser == null) ? string.Empty : originalUser.Name);
			result = SaveMetadata(array, finalItem, strUserLoginName, bIsInDropOffZone: false, string.Empty);
		}
		return result;
	}

	internal static bool FieldShouldBeCopied(string fieldName)
	{
		if (string.IsNullOrEmpty(fieldName))
		{
			return false;
		}
		if (fieldName != SPBuiltInFieldNames.CreatedBy && fieldName != SPBuiltInFieldNames.ModifiedBy && fieldName != SPBuiltInFieldNames.CheckoutUser && fieldName != SPBuiltInFieldId.Created_x0020_By.ToString() && fieldName != SPBuiltInFieldId.Modified_x0020_By.ToString())
		{
			return fieldName != SPBuiltInFieldId.CheckoutUser.ToString();
		}
		return false;
	}

	internal static bool SaveMetadata(RecordsRepositoryProperty[] allProperties, SPListItem itemFinal, string strUserLoginName, bool bIsInDropOffZone, string strContentType)
	{
		if (itemFinal == null || allProperties == null)
		{
			return true;
		}
		bool flag = false;
		try
		{
			string name = itemFinal.ContentType.Name;
			string url = itemFinal.Url;
			if (allProperties.Length > 0)
			{
				SaveOriginalProperties(itemFinal, GetSubmissionXml(allProperties, name, url, strUserLoginName, strContentType), bIsInDropOffZone);
			}
			return true;
		}
		catch
		{
			return false;
		}
	}

	private static void SaveOriginalProperties(SPListItem item, string propertiesXml, bool bIsInDropOffZone)
	{
		CommonUtilities.ConfirmNotNullOrEmpty(propertiesXml, "propertiesXml");
		CommonUtilities.ConfirmNotNull(item, "item");
		if (bIsInDropOffZone)
		{
			item[RouterFieldIds.RoutingExistingProperties] = propertiesXml;
			item.SystemUpdate();
		}
		else
		{
			item.Audit.WriteAuditEventUnlimitedData(SPAuditEventType.Custom, Utility.GetResourceString(PolicyResourceManager.Ids.AuditEvent_SubmissionComplete), propertiesXml);
		}
	}

	private static string GetSubmissionXml(RecordsRepositoryProperty[] alProperties, string recordRouting, string sourceUrl, string userLoginName, string contentType)
	{
		string propagatedPropertyXml = GetPropagatedPropertyXml(alProperties);
		RecordsRepositoryProperty[] propagatedProperties = null;
		if (!string.IsNullOrEmpty(propagatedPropertyXml))
		{
			EcmDocumentRouterPropagatedProperties ecmDocumentRouterPropagatedProperties = new EcmDocumentRouterPropagatedProperties(propagatedPropertyXml);
			userLoginName = ecmDocumentRouterPropagatedProperties.UserLoginName;
			sourceUrl = ecmDocumentRouterPropagatedProperties.SourceUrl;
			recordRouting = ecmDocumentRouterPropagatedProperties.RecordRouting;
			propagatedProperties = ecmDocumentRouterPropagatedProperties.Properties;
		}
		XmlDocument xmlDocument = new XmlDocument();
		XmlNode xmlNode = xmlDocument.CreateNode(XmlNodeType.Element, "RecordsRepositorySubmission", "");
		xmlDocument.AppendChild(xmlNode);
		XmlNode propertyXmlStream = GetPropertyXmlStream(xmlDocument, alProperties, propagatedProperties);
		xmlNode.AppendChild(propertyXmlStream);
		XmlNode xmlNode2 = xmlDocument.CreateNode(XmlNodeType.Element, "RecordRouting", "");
		xmlNode2.InnerXml = (string.IsNullOrEmpty(recordRouting) ? string.Empty : SPHttpUtility.HtmlEncode(recordRouting));
		xmlNode.AppendChild(xmlNode2);
		XmlNode xmlNode3 = xmlDocument.CreateNode(XmlNodeType.Element, "SourceUrl", "");
		xmlNode3.InnerXml = (string.IsNullOrEmpty(sourceUrl) ? string.Empty : SPHttpUtility.HtmlEncode(sourceUrl));
		xmlNode.AppendChild(xmlNode3);
		XmlNode xmlNode4 = xmlDocument.CreateNode(XmlNodeType.Element, "UserLoginName", "");
		xmlNode4.InnerXml = (string.IsNullOrEmpty(userLoginName) ? string.Empty : SPHttpUtility.HtmlEncode(userLoginName));
		xmlNode.AppendChild(xmlNode4);
		XmlNode xmlNode5 = xmlDocument.CreateNode(XmlNodeType.Element, "ContentType", "");
		xmlNode5.InnerXml = (string.IsNullOrEmpty(contentType) ? string.Empty : SPHttpUtility.HtmlEncode(contentType));
		xmlNode.AppendChild(xmlNode4);
		return xmlDocument.InnerXml;
	}

	private static XmlNode GetPropertyXmlStream(XmlDocument xmldData, RecordsRepositoryProperty[] alProperties, RecordsRepositoryProperty[] propagatedProperties)
	{
		XmlNode xmlNode = xmldData.CreateNode(XmlNodeType.Element, "Properties", "");
		if (alProperties != null)
		{
			XmlNode xmlNode2 = null;
			XmlNode xmlNode3 = null;
			XmlNode xmlNode4 = null;
			XmlNode xmlNode5 = null;
			XmlNode xmlNode6 = null;
			RecordsRepositoryProperty[] array = ((propagatedProperties == null) ? alProperties : propagatedProperties);
			RecordsRepositoryProperty[] array2 = array;
			foreach (RecordsRepositoryProperty recordsRepositoryProperty in array2)
			{
				if (!string.IsNullOrEmpty(recordsRepositoryProperty.Name))
				{
					xmlNode2 = xmldData.CreateNode(XmlNodeType.Element, "Property", "");
					xmlNode3 = xmldData.CreateNode(XmlNodeType.Element, "Name", "");
					xmlNode3.InnerXml = SPHttpUtility.HtmlEncode(recordsRepositoryProperty.Name);
					xmlNode2.AppendChild(xmlNode3);
					string text = recordsRepositoryProperty.Value;
					if (string.IsNullOrEmpty(text))
					{
						text = "";
					}
					xmlNode4 = xmldData.CreateNode(XmlNodeType.Element, "Value", "");
					xmlNode4.InnerXml = SPHttpUtility.HtmlEncode(text);
					xmlNode2.AppendChild(xmlNode4);
					if (!string.IsNullOrEmpty(recordsRepositoryProperty.Type))
					{
						xmlNode5 = xmldData.CreateNode(XmlNodeType.Element, "Type", "");
						xmlNode5.InnerXml = SPHttpUtility.HtmlEncode(recordsRepositoryProperty.Type);
						xmlNode2.AppendChild(xmlNode5);
					}
					if (!string.IsNullOrEmpty(recordsRepositoryProperty.Other))
					{
						xmlNode6 = xmldData.CreateNode(XmlNodeType.Element, "Other", "");
						xmlNode6.InnerXml = SPHttpUtility.HtmlEncode(recordsRepositoryProperty.Other);
						xmlNode2.AppendChild(xmlNode6);
					}
					xmlNode.AppendChild(xmlNode2);
				}
			}
		}
		return xmlNode;
	}

	private static void TryDeleteItem(SPItem item)
	{
		try
		{
			item?.Delete();
		}
		catch
		{
		}
	}

	private static string GetRecordsRepositoryPropertyByKey(RecordsRepositoryProperty[] alProperties, string key)
	{
		foreach (RecordsRepositoryProperty recordsRepositoryProperty in alProperties)
		{
			if (string.Equals(recordsRepositoryProperty.Name, key, StringComparison.OrdinalIgnoreCase))
			{
				return recordsRepositoryProperty.Value;
			}
		}
		return null;
	}

	private static string GetPropagatedPropertyXml(RecordsRepositoryProperty[] alProperties)
	{
		return GetRecordsRepositoryPropertyByKey(alProperties, EcmDocumentRouter.PropagatedPropertiesXmlKey);
	}

	internal static void StrOfficialFileResult(StringBuilder sb, OfficialFileResult ofr)
	{
		if (sb == null)
		{
			throw new ArgumentNullException("sb");
		}
		Utility.StringNodeNameValue(sb, "ResultCode", ofr.ToString());
	}

	internal static string StrSubmitResult(OfficialFileResult ofr, string strUrl, string strCustomInfo)
	{
		StringBuilder stringBuilder = new StringBuilder();
		StrOfficialFileResult(stringBuilder, ofr);
		switch (ofr)
		{
		case OfficialFileResult.Success:
		case OfficialFileResult.MoreInformation:
			Utility.StringNodeNameValue(stringBuilder, "ResultUrl", strUrl);
			Utility.StringNodeNameValue(stringBuilder, CustomProcessingResult, strCustomInfo, bHtmlEncode: false);
			break;
		default:
			Utility.StringNodeNameValue(stringBuilder, "AdditionalInformation", strUrl);
			break;
		}
		return stringBuilder.ToString();
	}
}
