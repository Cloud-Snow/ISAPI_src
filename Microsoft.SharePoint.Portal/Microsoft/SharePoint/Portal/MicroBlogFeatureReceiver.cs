using System;
using System.Collections.Generic;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal;

internal sealed class MicroBlogFeatureReceiver : SPFeatureReceiver
{
	private const int MySitePersonalSiteWebTemplateID = 21;

	private const string XmlSchemaSelectorPrefix = "/List/Fields/Field[@ID='";

	private const string XmlSchemaSelectorSuffix = "']";

	private const string FieldMicroBlogTypeGuid = "{35329af5-04eb-44ee-89ae-9b5e4b5ecd9d}";

	private const string FieldMicroBlogTypeXmlSchemaSelector = "/List/Fields/Field[@ID='{35329af5-04eb-44ee-89ae-9b5e4b5ecd9d}']";

	private const string PublishedFeedListRelativePath = "/Lists/PublishedFeed";

	private static object m_syncRoot = new object();

	private SPLog m_log;

	private static string HashTagsFieldInternalName = "HashTags";

	private static SPContentTypeId MicrofeedBase_ContentTypeId = new SPContentTypeId("0x01FD");

	private static Guid SearchTags1FieldGuid = new Guid("69CF2D73-CB7A-4350-A1EF-77E60784D539");

	private static Guid SearchTags2FieldGuid = new Guid("ADB5312C-EA55-4A11-B372-00DB6F44AF01");

	private static Guid SearchTags3FieldGuid = new Guid("4C2E5C81-AA40-4A0F-A1BA-0ADD07E00AC5");

	private static Guid HashTagsTermSetId = new Guid("3CEB0050-69A1-40E7-A427-83E2FAC80C27");

	private SPLog Log
	{
		get
		{
			if (m_log == null)
			{
				m_log = SPLog.GetInstance(GetType());
			}
			return m_log;
		}
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		Log.InfoTag(2467853u, "FeatureActivated: MicroBlogFeatureReceiver: Begin ");
		SPWeb webNonElevated = properties.Feature.Parent as SPWeb;
		if (webNonElevated == null)
		{
			Log.InfoTag(2467854u, "FeatureActivated: MicroBlogFeatureReceiver could not resolve the scope of the activated feature to a web.");
			throw new InvalidOperationException("MicroBlogFeatureReceiver: Web not found.");
		}
		try
		{
			string listURL = webNonElevated.Url.TrimEnd('/') + "/Lists/PublishedFeed";
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				Log.InfoTag(2467855u, "FeatureActivated: MicroBlogFeatureReceiver: My Site MicroBlog List activation request on Web = [" + webNonElevated.Url + "]");
				using SPSite sPSite = new SPSite(listURL, SPUserToken.SystemAccount);
				using SPWeb sPWeb = sPSite.OpenWeb();
				if (sPWeb == null)
				{
					Log.InfoTag(2467856u, "FeatureActivated: MicroBlogFeatureReceiver could not resolve the scope of the activated feature to a web.");
					throw new InvalidOperationException("MicroBlogFeatureReceiver: Web not found.");
				}
				sPWeb.AllowUnsafeUpdates = true;
				SPList list = sPWeb.GetList(listURL);
				if (list == null)
				{
					throw new InvalidOperationException("MicroBlogFeatureReceiver Status3: Error_PublishedFeedList_NotFound");
				}
				if (list.RestrictUserUpdates)
				{
					Log.InfoTag(5572480u, "FeatureActivated: MicroBlogFeatureReceiver: micro blog list is already restricted with {0} items", list.ItemCount);
				}
				Log.InfoTag(2467857u, "FeatureActivated: MicroBlogFeatureReceiver Updating Private Folder ACL [" + listURL + "]");
				UpdatePrivateFolderACL(webNonElevated, list);
				list = sPWeb.GetList(listURL);
				if (list == null)
				{
					throw new InvalidOperationException("MicroBlogFeatureReceiver Status2: Error_PublishedFeedList_NotFound");
				}
				if (webNonElevated.WebTemplateId == 21)
				{
					Log.InfoTag(2467858u, "FeatureActivated: MicroBlogFeatureReceiver Updating Folder Permissions [" + listURL + "]");
					SetMicrofeedListPermissions(sPWeb, list);
				}
				Log.InfoTag(2467859u, "FeatureActivated: MicroBlogFeatureReceiver Setting to RestrictedList [" + listURL + "]");
				ConvertToRestrictedList(list);
				Log.InfoTag(2467860u, "FeatureActivated: MicroBlogFeatureReceiver Granting Cross Farm Access [" + listURL + "]");
				GrantCrossFarmApplicationPermissions(sPWeb);
				UpdateFeedListSchema(sPWeb, list);
			});
			Log.InfoTag(2467861u, "FeatureActivated: MicroBlogFeatureReceiver: Web = [" + webNonElevated.Url + "]");
		}
		catch (Exception ex)
		{
			Log.InfoTag(2467862u, "FeatureActivated: MicroBlogFeatureReceiver: My Site MicroBlog List FeatureActivated failed - Exception [" + ex.ToString() + "]");
			DeleteMBList(webNonElevated);
			throw;
		}
		Log.InfoTag(2467863u, "FeatureActivated: MicroBlogFeatureReceiver: End ");
	}

	private void SetMicrofeedListPermissions(SPWeb web, SPList mbList)
	{
		bool allowUnsafeUpdates = web.AllowUnsafeUpdates;
		try
		{
			Log.InfoTag(2467864u, "MicroBlogFeatureReceiver.SetMicrofeedListPermissions: Updating list permissions...");
			mbList.BreakRoleInheritance(copyRoleAssignments: true);
			string allUsersLoginName = UserProfileGlobal.GetAllUsersLoginName(web);
			SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(allUsersLoginName, string.Empty, string.Empty, string.Empty);
			SPRoleDefinition sPRoleDefinition = web.RoleDefinitions.GetByType(SPRoleType.Contributor);
			if ((sPRoleDefinition.BasePermissions & SPBasePermissions.ViewListItems) == 0 || (sPRoleDefinition.BasePermissions & SPBasePermissions.AddListItems) == 0 || (sPRoleDefinition.BasePermissions & SPBasePermissions.DeleteListItems) == 0)
			{
				Log.InfoTag(2467865u, "MicroBlogFeatureReceiver.SetMicrofeedListPermissions: Contributor role does not have sufficient permissions, checking to see if Microfeed Contributor role exists...");
				string localizedString = SPUtility.GetLocalizedString("$Resources:spscore,MicroBlogListFeature_ContributorRoleName", null, web.Language);
				SPRoleDefinition sPRoleDefinition2 = null;
				foreach (SPRoleDefinition roleDefinition in web.RoleDefinitions)
				{
					if (string.Equals(roleDefinition.Name, localizedString))
					{
						Log.InfoTag(2467866u, "MicroBlogFeatureReceiver.SetMicrofeedListPermissions: Microfeed Contributor role exists.");
						sPRoleDefinition2 = roleDefinition;
						break;
					}
				}
				if (sPRoleDefinition2 == null)
				{
					Log.InfoTag(2467867u, "MicroBlogFeatureReceiver.SetMicrofeedListPermissions: Microfeed Contributor role does not exist so we have to create it...");
					sPRoleDefinition2 = new SPRoleDefinition();
					sPRoleDefinition2.BasePermissions = SPBasePermissions.ViewListItems | SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.DeleteListItems | SPBasePermissions.OpenItems | SPBasePermissions.ViewVersions | SPBasePermissions.DeleteVersions | SPBasePermissions.ManagePersonalViews | SPBasePermissions.ViewFormPages | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.CreateSSCSite | SPBasePermissions.BrowseDirectories | SPBasePermissions.BrowseUserInfo | SPBasePermissions.AddDelPrivateWebParts | SPBasePermissions.UpdatePersonalWebParts | SPBasePermissions.UseClientIntegration | SPBasePermissions.UseRemoteAPIs | SPBasePermissions.CreateAlerts | SPBasePermissions.EditMyUserInfo;
					sPRoleDefinition2.Name = localizedString;
					sPRoleDefinition2.Description = SPUtility.GetLocalizedString("$Resources:spscore,MicroBlogListFeature_ContributorRoleDescription", null, web.Language);
					web.FirstUniqueRoleDefinitionWeb.RoleDefinitions.Add(sPRoleDefinition2);
					web.FirstUniqueRoleDefinitionWeb.Update();
					Log.InfoTag(2467868u, "MicroBlogFeatureReceiver.SetMicrofeedListPermissions: Microfeed Contributor role created and added to the web.");
				}
				sPRoleDefinition = web.FirstUniqueRoleDefinitionWeb.RoleDefinitions[sPRoleDefinition2.Name];
			}
			sPRoleAssignment.RoleDefinitionBindings.Add(sPRoleDefinition);
			mbList.RoleAssignments.Add(sPRoleAssignment);
			mbList.Update();
			Log.InfoTag(2467869u, "MicroBlogFeatureReceiver.SetMicrofeedListPermissions: List permissions successfully set.");
		}
		finally
		{
			web.AllowUnsafeUpdates = allowUnsafeUpdates;
		}
	}

	private void GrantCrossFarmApplicationPermissions(SPWeb web)
	{
		ULS.SendTraceTag(1577177u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MicroBlogFeatureReceiver.GrantCrossFarmApplicationPermissions: Begin granting application permissions");
		try
		{
			SPServiceContext context = SPServiceContext.GetContext(web.Site);
			if (context != null)
			{
				try
				{
					ULS.SendTraceTag(1577178u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MicroBlogFeatureReceiver.GrantCrossFarmApplicationPermissions: attempt to grant application permissions to {0}", SPS2SAppContext.InternalApplicationId);
					SPSocialAppPermission sPSocialAppPermission = SPSocialAppPermission.Create("http://sharepoint/social/microfeed", SPAppPrincipalPermissionKind.Manage);
					SPSocialAppPermission[] permissions = new SPSocialAppPermission[1] { sPSocialAppPermission };
					SPAppPrincipal appPrincipal = SPS2SAppContext.GetAppPrincipal(web);
					SPSocialPermissionProvider.GrantPermission(web, null, appPrincipal, permissions);
					Log.InfoTag(2467870u, "MicroBlogFeatureReceiver.GrantCrossFarmApplicationPermissions: Successfully granted application permissions to {0}", SPS2SAppContext.InternalApplicationId);
					return;
				}
				catch (Exception ex)
				{
					string output = "MicroBlogFeatureReceiver.GrantCrossFarmApplicationPermissions: Attempted to grant permissions and failed: " + ex.ToString();
					ULS.SendTraceTag(1577179u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, output);
					Log.WarningTag(2467871u, output);
				}
			}
		}
		catch (Exception ex2)
		{
			string output2 = "MicroBlogFeatureReceiver.GrantCrossFarmApplicationPermissions: An unexpected but non-fatal exception occurred: " + ex2.ToString();
			ULS.SendTraceTag(1577180u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, output2);
			Log.WarningTag(2467872u, output2);
		}
		ULS.SendTraceTag(1577181u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MicroBlogFeatureReceiver.GrantCrossFarmApplicationPermissions: Configuration did not allow permissions to be granted. They must be granted later using the Add-SPSocialPermissions cmdlet.");
	}

	private void DeleteMBList(SPWeb web)
	{
		string strUrl = web.Url.TrimEnd('/') + "/Lists/PublishedFeed";
		SPList list = web.GetList(strUrl);
		if (list != null)
		{
			Log.InfoTag(2467875u, "FeatureDeactivating: MicroBlogFeatureReceiver About to Delete List [" + "PublishedFeed".ToString() + "], on Web = [" + web.Url.ToString() + "]");
			if (!list.AllowDeletion)
			{
				Log.InfoTag(2480025u, "MicroBlogFeatureReceiver.DeleteMBList: Setting AllowDeletion to true on List [" + "PublishedFeed".ToString() + "], on Web = [" + web.Url.ToString() + "]");
				list.AllowDeletion = true;
				list.Update();
			}
			list.Delete();
			Log.InfoTag(2467904u, "FeatureDeactivating: MicroBlogFeatureReceiver Deleted List [" + "PublishedFeed".ToString() + "], on Web = [" + web.Url.ToString() + "]");
			return;
		}
		throw new InvalidOperationException("MicroBlogFeatureReceiver Status: Error_PublishedFeedList_NotFound");
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		Log.InfoTag(2467873u, "FeatureDeactivating: MicroBlogFeatureReceiver DeActivating My Site MicroBlog List Feature");
		try
		{
			if (!(properties.Feature.Parent is SPSite sPSite))
			{
				if (!(properties.Feature.Parent is SPWeb sPWeb))
				{
					Log.InfoTag(2467874u, "FeatureDeactivating: MicroBlogFeatureReceiver could not resolve the scope of the activated feature to a web or a site.");
					throw new InvalidOperationException("MicroBlogFeatureReceiver: Web not found.");
				}
				DeleteMBList(sPWeb);
				Log.InfoTag(2467905u, "FeatureDeactivating: MicroBlogFeatureReceiver My Site MicroBlog List Feature DeActivation on Web = [" + sPWeb.Url.ToString() + "]");
			}
			else
			{
				Log.InfoTag(2467906u, "FeatureDeactivating: MicroBlogFeatureReceiver My Site MicroBlog List Feature DeActivation on Site = [" + sPSite.Url.ToString() + "]");
			}
		}
		catch (Exception ex)
		{
			Log.InfoTag(2467907u, "FeatureDeactivating: MicroBlogFeatureReceiver Error: My Site MicroBlog List Feature DeActivation - Exception [" + ex.ToString() + "]");
			throw;
		}
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		Log.InfoTag(2467908u, "FeatureUpgrading: MicroBlogFeatureReceiver...");
		if (properties == null)
		{
			Log.InfoTag(2467909u, "FeatureUpgrading: MicroBlogFeatureReceiver missing feature receiver properties.");
			throw new ArgumentNullException("properties");
		}
		if (!(properties.Feature.Parent is SPWeb sPWeb))
		{
			Log.InfoTag(2470994u, "FeatureUpgrading: MicroBlogFeatureReceiver could not resolve the web scope of the activated feature.");
			throw new SPException(SPResource.GetString("FeatureIsNotWebScope"));
		}
		if (upgradeActionName == null)
		{
			Log.InfoTag(2467910u, "FeatureUpgrading: MicroBlogFeatureReceiver missing upgrade action.");
			throw new ArgumentNullException("upgradeActionName");
		}
		if (upgradeActionName.Equals("UpdateImageAndPreventListDeletion", StringComparison.OrdinalIgnoreCase))
		{
			UpdateImageAndPreventListDeletion(sPWeb);
		}
		else if (string.Equals(upgradeActionName, "UpdateFeedListSchema", StringComparison.Ordinal))
		{
			try
			{
				if (sPWeb != null)
				{
					ElevateAndUpdateFeedListSchema(sPWeb);
				}
			}
			catch (Exception exception)
			{
				Log.ErrorTag(2476123u, "Error in MySiteMicroBlog UpdateFeedListSchema", exception);
			}
		}
		else if (upgradeActionName.Equals("MakeMicrofeedListVisible", StringComparison.OrdinalIgnoreCase))
		{
			try
			{
				MakeMicrofeedListVisible(sPWeb);
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(6914628u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "FeatureUpgrading: MicroBlogFeatureReceiver MakeMicrofeedListVisible: Upgrade failed. Catching exception and skipping further upgrade attempts for this action. Exception: {0}", ex.Message);
			}
		}
		Log.InfoTag(2467912u, "FeatureUpgrading: MicroBlogFeatureReceiver complete");
	}

	public void ConvertToRestrictedList(SPList list)
	{
		if (!list.RestrictUserUpdates)
		{
			list.RestrictUserUpdates = true;
			list.Update();
			Log.InfoTag(2467913u, $"MicroBlogFeatureReceiver ConvertToRestrictedList List[Title:{list.Title} ID:{list.ID}] Complete");
		}
	}

	private SPList GetMicroBlogList(SPWeb web)
	{
		Log.InfoTag(6416022u, "FeatureUpgrading: MicroBlogFeatureReceiver GetMicroBlogList Started");
		string strUrl = SPUrlUtility.CombineUrl(web.Url, "/Lists/PublishedFeed");
		SPList list = web.GetList(strUrl);
		if (list == null)
		{
			Log.InfoTag(6416023u, "FeatureUpgrading: MicroBlogFeatureReceiver GetMicroBlogList Failed to get list object");
		}
		Log.InfoTag(6416024u, "FeatureUpgrading: MicroBlogFeatureReceiver GetMicroBlogList Ended");
		return list;
	}

	private void UnhideMicrofeedList(SPList mbList)
	{
		if (mbList == null)
		{
			ULS.SendTraceTag(6914629u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "FeatureUpgrading: MicroBlogFeatureReceiver UnhideMicrofeedList list returned as null for ({0})", mbList.ParentWeb.Url);
		}
		else if (!mbList.Hidden)
		{
			Log.InfoTag(6914630u, "FeatureUpgrading: MicroBlogFeatureReceiver UnhideMicrofeedList list already visible");
		}
		else
		{
			Log.InfoTag(6914631u, "FeatureUpgrading: MicroBlogFeatureReceiver UnhideMicrofeedList list exists but hidden, making it visible to search crawler and customer in site content UI");
			mbList.Hidden = false;
			mbList.Update();
		}
	}

	private void MakeMicrofeedListVisible(SPWeb web)
	{
		Log.InfoTag(6914632u, "FeatureUpgrading: MicroBlogFeatureReceiver MakeListVisible Started");
		try
		{
			SPList microBlogList = GetMicroBlogList(web);
			UnhideMicrofeedList(microBlogList);
		}
		catch (SPException ex)
		{
			if (ex.ErrorCode == -2130575339 || ex.ErrorCode == -2130575305)
			{
				Log.InfoTag(6914633u, "MicroBlogFeatureReceiver MakeListVisible got Save Conflict and retrying once for ({0})", web.Url);
				using SPSite sPSite = new SPSite(web.Site.ID);
				using SPWeb web2 = sPSite.OpenWeb(web.ID);
				SPList microBlogList2 = GetMicroBlogList(web2);
				UnhideMicrofeedList(microBlogList2);
			}
		}
		Log.InfoTag(6914634u, "FeatureUpgrading: MicroBlogFeatureReceiver MakeListVisible Complete");
	}

	private void UpdateImageAndPreventListDeletion(SPWeb web)
	{
		Log.InfoTag(2470995u, "FeatureUpgrading: MicroBlogFeatureReceiver UpdateImageAndPreventListDeletion Started");
		try
		{
			string strUrl = SPUrlUtility.CombineUrl(web.Url, "/Lists/PublishedFeed");
			SPList list = web.GetList(strUrl);
			if (list != null)
			{
				Log.InfoTag(2470996u, "FeatureUpgrading: MicroBlogFeatureReceiver UpdateImageAndPreventListDeletion BEGIN Update image and prevent deletion of list [" + "PublishedFeed".ToString() + "], on Web = [" + web.Url.ToString() + "]");
				try
				{
					list.ImageUrl = "/" + SPUrlUtility.CombineUrl(SPUtility.ContextLayoutsFolder, "/images/itgen.png");
					list.AllowDeletion = false;
					list.Update();
				}
				catch (SPException ex)
				{
					if (ex.ErrorCode != -2130575339 && ex.ErrorCode != -2130575305)
					{
						throw;
					}
					Log.InfoTag(2470997u, "MicroBlogFeatureReceiver UpdateImageAndPreventListDeletion got Save Conflict and retrying once for ({0})", web.Url);
					using SPSite sPSite = new SPSite(web.Site.ID);
					using (sPSite.OpenWeb(web.ID))
					{
						list = web.GetList(strUrl);
						list.ImageUrl = "/" + SPUrlUtility.CombineUrl(SPUtility.ContextLayoutsFolder, "/images/itgen.png");
						list.AllowDeletion = false;
						list.Update();
					}
				}
				Log.InfoTag(2470998u, "FeatureUpgrading: MicroBlogFeatureReceiver UpdateImageAndPreventListDeletion END Update image and prevent deletion of list [" + "PublishedFeed".ToString() + "], on Web = [" + web.Url.ToString() + "]");
			}
			else
			{
				Log.InfoTag(2470999u, "FeatureUpgrading: MicroBlogFeatureReceiver UpdateImageAndPreventListDeletion: Upgrade failed. List could not be found for ({0}).", web.Url);
			}
		}
		catch (Exception ex2)
		{
			Log.InfoTag(2471000u, "FeatureUpgrading: MicroBlogFeatureReceiver UpdateImageAndPreventListDeletion: Upgrade failed. Catching exception and skipping further upgrade attempts for this action. Exception [" + ex2.ToString() + "]");
		}
		Log.InfoTag(2471001u, "FeatureUpgrading: MicroBlogFeatureReceiver UpdateImageAndPreventListDeletion Complete");
	}

	public void UpdatePrivateFolderACL(SPWeb web, SPList mbList)
	{
		Log.InfoTag(2467923u, "MicroBlogFeatureReceiver.UpdatePrivateFolderACL: ...");
		bool allowUnsafeUpdates = web.AllowUnsafeUpdates;
		try
		{
			web.AllowUnsafeUpdates = true;
			Log.InfoTag(2467924u, "MicroBlogFeatureReceiver.UpdatePrivateFolderACL: Updating PrivateFolder Permissions...");
			SPListItemCollection sPListItemCollection = SPMicrofeedStore.QueryForPrivateFolderItems(mbList);
			if (sPListItemCollection.Count != 1)
			{
				throw new InvalidOperationException("MicroBlogFeatureReceiver.UpdatePrivateFolderACL: Status: PrivateFolder selection error");
			}
			SPListItem privateFolder = sPListItemCollection[0];
			SPMicrofeedStore.UpdatePrivateFolderPermissions(web, privateFolder);
		}
		catch (Exception ex)
		{
			Log.InfoTag(2467933u, "MicroBlogFeatureReceiver.UpdatePrivateFolderACL: failed - Exception [" + ex.ToString() + "]");
			throw;
		}
		finally
		{
			web.AllowUnsafeUpdates = allowUnsafeUpdates;
		}
		Log.InfoTag(2467934u, "MicroBlogFeatureReceiver.UpdatePrivateFolderACL: Complete");
	}

	private void ElevateAndUpdateFeedListSchema(SPWeb webNonElevated)
	{
		if (webNonElevated == null)
		{
			Log.InfoTag(2476124u, "FeatureUpgrading: UpdateFeedListSchema unable to aquire web from feature receiver properties.");
			return;
		}
		string listURL = webNonElevated.Url.TrimEnd('/') + "/Lists/PublishedFeed";
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(listURL);
			using SPWeb sPWeb = sPSite.OpenWeb();
			SPList list = sPWeb.GetList(listURL);
			if (list == null)
			{
				Log.InfoTag(2476125u, "FeatureUpgrading: MicroBlogFeatureReceiver UpgradeMicroBlogSchemaForMediaFields unable to aquire elevated list.");
				throw new InvalidOperationException("FeatureUpgrading: MicroBlogFeatureReceiver UpgradeMicroBlogSchemaForMediaFields : Error_PublishedFeedList_NotFound");
			}
			UpdateFeedListSchema(sPWeb, list);
		});
	}

	private static void UpdateFeedListSchema(SPWeb web, SPList microfeedList)
	{
		if (web == null)
		{
			return;
		}
		if (web.Site != null && web.Site.Features != null && web.Site.Features[Microsoft.SharePoint.Taxonomy.FeatureIds.Taxonomy] == null)
		{
			web.Site.Features.Add(Microsoft.SharePoint.Taxonomy.FeatureIds.Taxonomy, force: true);
		}
		if (microfeedList == null)
		{
			return;
		}
		SPContentType sPContentType = null;
		foreach (SPContentType contentType in microfeedList.ContentTypes)
		{
			if (contentType.Id.Parent == MicrofeedBase_ContentTypeId)
			{
				sPContentType = contentType;
				break;
			}
		}
		if (sPContentType != null)
		{
			try
			{
				if (sPContentType.FieldLinks[SearchTags1FieldGuid] != null)
				{
					sPContentType.FieldLinks.Delete(SearchTags1FieldGuid);
				}
				if (sPContentType.FieldLinks[SearchTags2FieldGuid] != null)
				{
					sPContentType.FieldLinks.Delete(SearchTags2FieldGuid);
				}
				if (sPContentType.FieldLinks[SearchTags3FieldGuid] != null)
				{
					sPContentType.FieldLinks.Delete(SearchTags3FieldGuid);
				}
				TaxonomyField taxonomyField = null;
				if (!web.AvailableFields.Contains(MBUtilities.HashTagsFieldGuid))
				{
					web.Fields.AddFieldAsXml(CreateFieldXml("HashTags", "Some description", HashTagsFieldInternalName, HashTagsFieldInternalName, MBUtilities.HashTagsFieldGuid.ToString(), "TaxonomyFieldTypeMulti"));
					taxonomyField = web.Fields.GetFieldByInternalName(HashTagsFieldInternalName) as TaxonomyField;
					taxonomyField.TermSetId = HashTagsTermSetId;
					taxonomyField.AllowMultipleValues = true;
					taxonomyField.ShowInDisplayForm = true;
					taxonomyField.ShowInNewForm = false;
					taxonomyField.ShowInEditForm = false;
					taxonomyField.Update();
				}
				else
				{
					taxonomyField = web.AvailableFields.GetFieldByInternalName(HashTagsFieldInternalName) as TaxonomyField;
				}
				if (sPContentType.FieldLinks[MBUtilities.HashTagsFieldGuid] == null && taxonomyField != null)
				{
					SPFieldLink fieldLink = new SPFieldLink(taxonomyField);
					sPContentType.FieldLinks.Add(fieldLink);
				}
				sPContentType.Update();
				return;
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(2476126u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "UpdataFeedListSchema: could not add HashTagsField to Microfeed content type. Exception: {0} {1}", ex.Message, ex.StackTrace);
				return;
			}
		}
		ULS.SendTraceTag(2476127u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "UpdataFeedListSchema: could not find microfeed content type.");
	}

	private static string CreateFieldXml(string displayName, string description, string staticName, string internalName, string fieldGuid, string type)
	{
		XmlDocument xmlDocument = new XmlDocument();
		XmlElement xmlElement = xmlDocument.CreateElement("Field");
		xmlElement.SetAttribute("Type", type);
		xmlElement.SetAttribute("DisplayName", displayName);
		xmlElement.SetAttribute("StaticName", staticName);
		xmlElement.SetAttribute("Name", internalName);
		xmlElement.SetAttribute("ID", fieldGuid);
		xmlElement.SetAttribute("Description", description);
		return xmlElement.OuterXml;
	}
}
