using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class MySiteDocumentLibraryUpgrader : MySiteUpgraderBase
{
	internal const string DocumentSharingRoleDefinitionSecurityEventReceiverClassName = "Microsoft.SharePoint.Sharing.DocumentSharingRoleDefinitionSecurityEventReceiver";

	internal const string MySiteDocumentLibrarySecurityEventReceiverClassName = "Microsoft.SharePoint.Portal.UserProfiles.MySiteDocumentLibrarySecurityEventReceiver";

	internal const string LOCKEDROLEDEFID_EDIT = "LockedRoleDefId_Edit";

	internal const string LOCKEDROLEDEFID_VIEW = "LockedRoleDefId_View";

	internal const string STANDARD_EDITOR_ROLE_DEFINITION_NAME = "StandardEditorRoleDefinitionId";

	internal const string STANDARD_READER_ROLE_DEFINITION_NAME = "StandardReaderRoleDefinitionId";

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		try
		{
			if (properties == null)
			{
				throw new ArgumentNullException("properties");
			}
			SPFeature feature = properties.Feature;
			if (!(feature.Parent is SPSite sPSite))
			{
				throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "FeatureIsNotSiteScope"));
			}
			base.Log.InfoTag(2467987u, "Begin Do" + upgradeActionName + "() [SPWeb Url=" + sPSite.RootWeb.Url + "]");
			switch (upgradeActionName)
			{
			case "MySiteDocumentLibrary_ListTemplateUpgrade":
				DoMySiteDocumentLibrary_ListTemplateUpgrade(sPSite);
				break;
			case "MySiteDocumentLibrary_DeactivateSharedWithMeFeature":
				DoMySiteDocumentLibrary_DeactivateSharedWithMeFeature(sPSite);
				break;
			case "MySiteDocumentLibrary_ResetDocumentsBackupPermissions":
				DoMySiteDocumentLibrary_ResetDocumentsBackupPermissions(sPSite);
				break;
			case "MySiteDocumentLibrary_ChangeJSLinkForViews":
				DoMySiteDocumentLibrary_ChangeJSLinkForViews(sPSite);
				break;
			case "MySiteDocumentLibrary_ConvertSharedWithMeView":
				DoMySiteDocumentLibrary_ConvertSharedWithMeView(sPSite);
				break;
			case "MySiteDocumentLibrary_CleanupLegacyLibraryLinks":
				DoMySiteDocumentLibrary_CleanupLegacyLibraryLinks(sPSite);
				break;
			case "MySiteDocumentLibrary_ChangeSharedWithMeColumnOrder":
				DoMySiteDocumentLibrary_ChangeSharedWithMeColumnOrder(sPSite);
				break;
			case "MySiteDocumentLibrary_CleanUpCustomRoles":
				DoMySiteDocumentLibrary_CleanUpCustomRoles(sPSite);
				break;
			case "MySiteDocumentLibrary_UpdateSharingHintColumnToUsePrincipalCount":
				DoMySiteDocumentLibrary_UpdateSharingHintColumnToUsePrincipalCount(sPSite);
				break;
			case "MySiteDocumentLibrary_CreateSharedWithEveryoneFolder":
				DoMySiteDocumentLibrary_CreateSharedWithEveryoneFolder(sPSite);
				break;
			case "MySiteDocumentLibrary_RepermissionSharedWithEveryoneFolder":
				DoMySiteDocumentLibrary_RepermissionSharedWithEveryoneFolder(sPSite);
				break;
			case "MySiteDocumentLibrary_RemoveSharedWithMeView":
				DoMySiteDocumentLibrary_RemoveSharedWithMeView(sPSite);
				break;
			case "MySiteDocumentLibrary_EnsureListIncludedInMyFilesScope":
				EnsureListIncludedInMyFilesScope(sPSite);
				break;
			case "MySiteDocumentLibrary_DeleteSharedFoldersXSLTListViewWebPart":
				DoMySiteDocumentLibrary_DeleteSharedFoldersXSLTListViewWebPart(sPSite);
				break;
			case "MySiteDocumentLibrary_EnsureHomePage":
				DoMySiteDocumentLibrary_EnsureHomePage(sPSite, base.Log);
				break;
			case "MySiteDocumentLibrary_ChangeLibraryName":
				DoMySiteDocumentLibrary_ChangeLibraryName(sPSite);
				break;
			case "MySiteDocumentLibrary_UnregisterMySiteDocumentLibraryItemEventReceiver":
				DoMySiteDocumentLibrary_UnregisterMySiteDocumentLibraryItemEventReceiver(sPSite);
				break;
			case "MySiteDocumentLibrary_RemoveSharedFoldersWebPart":
				DoMySiteDocumentLibrary_RemoveSharedFoldersWebPart(sPSite);
				break;
			case "MySiteDocumentLibrary_RemoveGroupDocumentViews":
				DoMySiteDocumentLibrary_RemoveGroupDocumentViews(sPSite);
				break;
			case "MySiteDocumentLibrary_EnsureFileSavePostProcessingEnabled":
				DoMySiteDocumentLibrary_EnsureFileSavePostProcessingEnabled(sPSite, reenable: false);
				break;
			case "MySiteDocumentLibrary_UnregisterLightWeightVersioningItemEventReceiver":
				DoMySiteDocumentLibrary_UnregisterLightWeightVersioningItemEventReceiver(sPSite);
				break;
			case "MySiteDocumentLibrary_ReEnableFileSavePostProcessingEnabled":
				DoMySiteDocumentLibrary_EnsureFileSavePostProcessingEnabled(sPSite, reenable: true);
				break;
			}
			base.Log.InfoTag(2467988u, "End Do" + upgradeActionName + "() [SPWeb Url=" + sPSite.RootWeb.Url + "]");
		}
		catch (Exception ex)
		{
			base.Log.InfoTag(2467989u, "MySiteDocLib:MySiteDocumentLibraryUpgrader.FeatureUpgrading:Exception:" + ex.ToString());
			throw;
		}
	}

	private void DoMySiteDocumentLibrary_ListTemplateUpgrade(SPSite site)
	{
		SPWeb rootWeb = site.RootWeb;
		SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(rootWeb, fetchMetadata: false);
		if (mySiteDocumentLibrary != null && mySiteDocumentLibrary.BaseTemplate != SPListTemplateType.MySiteDocumentLibrary)
		{
			bool flag = true;
			foreach (SPList list3 in rootWeb.Lists)
			{
				if (list3.RootFolder.Url.Equals("DocumentsBackup", StringComparison.OrdinalIgnoreCase))
				{
					flag = false;
					break;
				}
			}
			if (flag)
			{
				Guid uniqueId = rootWeb.Lists.Add("My Documents Backup", "", "DocumentsBackup", "00BFEA71-E717-4E80-AA17-D0C71B360101", 101, "101", SPListTemplate.QuickLaunchOptions.On);
				SPList list = rootWeb.Lists.GetList(uniqueId, fetchMetadata: true);
				MySiteDocumentLibraryUtil.ResetListPermissions(list, allowGuestAccess: false);
				string text = site.Url.Substring(0, site.Url.IndexOf("/", 7, StringComparison.OrdinalIgnoreCase));
				try
				{
					foreach (SPFile file in mySiteDocumentLibrary.RootFolder.Files)
					{
						string text2 = file.Item["FileRef"] as string;
						base.Log.InfoTag(2467990u, "Copying file " + text2 + " to DocumentsBackup");
						file.CopyTo(text + text2.Replace("/" + mySiteDocumentLibrary.RootFolder.Url + "/", "/" + list.RootFolder.Url + "/"));
					}
					List<SPFolder> list2 = new List<SPFolder>();
					foreach (SPFolder subFolder in mySiteDocumentLibrary.RootFolder.SubFolders)
					{
						list2.Add(subFolder);
					}
					foreach (SPFolder item in list2)
					{
						if (item.Item != null)
						{
							string text3 = item.Item["FileRef"] as string;
							base.Log.InfoTag(2467991u, "Copying folder " + text3 + " to DocumentsBackup");
							item.CopyTo(text + text3.Replace("/" + mySiteDocumentLibrary.RootFolder.Url + "/", "/" + list.RootFolder.Url + "/"));
						}
						else
						{
							base.Log.InfoTag(2467992u, "Skipping copy of " + item.Name);
						}
					}
				}
				catch (Exception ex)
				{
					base.Log.ErrorTag(2467993u, "Error in MySiteDocumentLibraryUpgrader.DoMySiteDocumentLibrary_ListTemplateUpgrade(), continuing [SPWeb Url=" + rootWeb.Url + "], " + ex);
				}
			}
			mySiteDocumentLibrary.AllowDeletion = true;
			mySiteDocumentLibrary.Update();
			mySiteDocumentLibrary.Delete();
			base.Log.InfoTag(2467994u, "Deleted My Documents list");
		}
		else
		{
			base.Log.InfoTag(2467995u, "MySiteDocumentLibraryUpgrader.DoMySiteDocumentLibrary_ListTemplateUpgrade(): could not find a list to move, skipping [SPWeb Url=" + rootWeb.Url + "]");
		}
		DeactivateFeature(featureId: new Guid("592BAC92-CFA9-4A61-A0A5-4396DF9F0AC2"), features: site.Features);
		if (site.RootWeb.Features[MySiteConstants.MySiteDocumentLibraryFeatureGuid] != null)
		{
			base.Log.InfoTag(2467996u, "MySiteDocumentLibrary_ListTemplateUpgrade: Removing web-scoped feature [SPWeb Url=" + site.RootWeb.Url + "]");
			site.RootWeb.Features.Remove(MySiteConstants.MySiteDocumentLibraryFeatureGuid, force: true);
		}
		base.Log.InfoTag(2467997u, "Begin MySiteDocumentLibrary_ListTemplateUpgrade: ReactivateFeature()");
		ReactivateFeature(site.Features, MySiteConstants.MySiteDocumentLibraryFeatureGuid, addIfMissing: true);
		base.Log.InfoTag(2467998u, "End MySiteDocumentLibrary_ListTemplateUpgrade: ReactivateFeature()");
	}

	private void DoMySiteDocumentLibrary_DeactivateSharedWithMeFeature(SPSite site)
	{
		DeactivateFeature(featureId: new Guid("592BAC92-CFA9-4A61-A0A5-4396DF9F0AC2"), features: site.Features);
	}

	private void DoMySiteDocumentLibrary_ResetDocumentsBackupPermissions(SPSite site)
	{
		base.Log.InfoTag(2467999u, "Resetting permissions on My Documents Backup list");
		try
		{
			SPWeb rootWeb = site.RootWeb;
			SPList list = rootWeb.Lists["My Documents Backup"];
			MySiteDocumentLibraryUtil.ResetListPermissions(list, allowGuestAccess: false);
		}
		catch (Exception ex)
		{
			base.Log.InfoTag(2468000u, "Could not reset permissions on My Documents Backup list: " + ex.Message);
		}
	}

	private void DoMySiteDocumentLibrary_CleanupLegacyLibraryLinks(SPSite site)
	{
		base.Log.InfoTag(2468001u, "Cleaning up links to legacy document libraries");
		checked
		{
			try
			{
				SPWeb rootWeb = site.RootWeb;
				SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(rootWeb);
				if (mySiteDocumentLibrary == null)
				{
					base.Log.InfoTag(2468002u, "No MyDocs Library exists; nothing to cleanup.");
					return;
				}
				SPContentType sPContentType = rootWeb.AvailableContentTypes[SPBuiltInContentTypeId.LinkToDocument];
				if (sPContentType == null)
				{
					base.Log.InfoTag(2468003u, "No Link to Document content type exists; nothing to cleanup.");
					return;
				}
				SPContentType sPContentType2 = mySiteDocumentLibrary.ContentTypes[sPContentType.Name];
				if (sPContentType2 == null)
				{
					base.Log.InfoTag(2468032u, "No Link to Document content type exists; nothing to cleanup.");
					return;
				}
				SPListItemCollection items = mySiteDocumentLibrary.Items;
				for (int num = items.Count - 1; num >= 0; num--)
				{
					if (items[num].ProgId == "SharePoint.Link")
					{
						base.Log.InfoTag(2468033u, "Removing document link: " + items[num].DisplayName);
						try
						{
							items.Delete(num);
						}
						catch (Exception ex)
						{
							base.Log.WarningTag(2468034u, "Could not clean up link: " + ex.Message);
						}
					}
				}
				base.Log.InfoTag(2468035u, "Removing LinkToDocument ContentType");
				mySiteDocumentLibrary.ContentTypes.Delete(sPContentType2.Id);
			}
			catch (Exception ex2)
			{
				base.Log.WarningTag(2468036u, "Could not clean up links to legacy document libraries: " + ex2.Message);
			}
		}
	}

	private void DoMySiteDocumentLibrary_ChangeJSLinkForViews(SPSite site)
	{
		base.Log.InfoTag(2468037u, "Updating JSLink property for My Site Document Library views");
		List<SPView> list = new List<SPView>();
		SPWeb rootWeb = site.RootWeb;
		SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(rootWeb);
		if (mySiteDocumentLibrary != null)
		{
			foreach (SPView view in mySiteDocumentLibrary.Views)
			{
				if (view.BaseViewID == "51" || view.BaseViewID == "54")
				{
					list.Add(view);
				}
			}
		}
		foreach (SPView item in list)
		{
			item.JSLink = "mydocs.js";
			item.Update();
		}
	}

	private void DoMySiteDocumentLibrary_ConvertSharedWithMeView(SPSite site)
	{
		base.Log.InfoTag(2468038u, "Deleting separate list for Shared With Me");
		SPWeb rootWeb = site.RootWeb;
		try
		{
			if (rootWeb.AllProperties.ContainsKey("c_MySiteDocumentsSharedWithMeListId"))
			{
				rootWeb.AllProperties.Remove("c_MySiteDocumentsSharedWithMeListId");
				rootWeb.Update();
			}
		}
		catch (Exception ex)
		{
			base.Log.InfoTag(2468039u, "Error deleting separate list for Shared With Me: " + ex.Message);
		}
		base.Log.InfoTag(2468040u, "Setting permissions for My Site document library");
		SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(rootWeb);
		try
		{
			MySiteDocumentLibraryUtil.ResetListPermissions(mySiteDocumentLibrary, allowGuestAccess: true);
		}
		catch (Exception ex2)
		{
			base.Log.InfoTag(2468041u, "Error setting permissions for My Site document library: " + ex2.Message);
		}
		base.Log.InfoTag(2468042u, "Updating title for My Site document library");
		try
		{
			mySiteDocumentLibrary.Title = SPUtility.GetLocalizedString("$Resources:spscore,PeopleFeatures_MyDocuments_Text", null, rootWeb.Language);
			mySiteDocumentLibrary.Update();
		}
		catch (Exception ex3)
		{
			base.Log.InfoTag(2468043u, "Error updating title for My Site document library: " + ex3.Message);
		}
		base.Log.InfoTag(2468044u, "Adding Shared With Me view to My Site document library");
		try
		{
			StringCollection stringCollection = new StringCollection();
			stringCollection.AddRange(new string[5] { "DocIcon", "LinkFilename", "Modified", "Author", "Editor" });
			MethodInfo method = typeof(SPViewCollection).GetMethod("Add", BindingFlags.Instance | BindingFlags.NonPublic, null, new Type[11]
			{
				typeof(string),
				typeof(StringCollection),
				typeof(string),
				typeof(string),
				typeof(string),
				typeof(uint),
				typeof(bool),
				typeof(bool),
				typeof(SPViewCollection.SPViewType),
				typeof(bool),
				typeof(int)
			}, null);
			SPView sPView = (SPView)method.Invoke(mySiteDocumentLibrary.Views, new object[11]
			{
				"SharedWithMe",
				stringCollection,
				"<OrderBy><FieldRef Name=\"Modified\" Ascending=\"FALSE\"/></OrderBy>",
				string.Empty,
				string.Empty,
				0u,
				true,
				false,
				SPViewCollection.SPViewType.Html,
				false,
				54
			});
			sPView.Title = "$Resources:spscore,PeopleFeatures_DocumentsSharedWithMeView_Text;";
			sPView.XslLink = "mydocs.xsl";
			sPView.JSLink = "mydocs.js";
			sPView.RowLimit = 0u;
			sPView.Update();
			MySiteDocumentLibraryUtil.AddSharedWithMeViewWebPart(mySiteDocumentLibrary);
		}
		catch (Exception ex4)
		{
			base.Log.InfoTag(2468045u, "Error adding Shared With Me view to My Site document library: " + ex4.Message);
		}
	}

	private void DoMySiteDocumentLibrary_ChangeSharedWithMeColumnOrder(SPSite site)
	{
		try
		{
			SPWeb rootWeb = site.RootWeb;
			SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(rootWeb);
			SPView sharedWithMeView = MySiteDocumentLibraryUtil.GetSharedWithMeView(mySiteDocumentLibrary);
			sharedWithMeView.ViewFields.MoveFieldTo("Author", 3);
			sharedWithMeView.Update();
		}
		catch (Exception ex)
		{
			base.Log.WarningTag(2468046u, "Error changing column order for Shared With Me view: " + ex.Message);
		}
	}

	private void DoMySiteDocumentLibrary_CleanUpCustomRoles(SPSite site)
	{
		try
		{
			RemoveEventReceiver(site.EventReceivers, "Microsoft.SharePoint.Sharing.DocumentSharingRoleDefinitionSecurityEventReceiver");
			SPWeb rootWeb = site.RootWeb;
			UpdateCustomRolesAndProperties(rootWeb, "LockedRoleDefId_Edit", "StandardEditorRoleDefinitionId", SPRoleType.Contributor, SPBasePermissions.ViewListItems | SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.DeleteListItems | SPBasePermissions.OpenItems | SPBasePermissions.ViewVersions | SPBasePermissions.DeleteVersions | SPBasePermissions.ManagePersonalViews | SPBasePermissions.ViewFormPages | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.CreateSSCSite | SPBasePermissions.BrowseDirectories | SPBasePermissions.BrowseUserInfo | SPBasePermissions.AddDelPrivateWebParts | SPBasePermissions.UpdatePersonalWebParts | SPBasePermissions.UseClientIntegration | SPBasePermissions.UseRemoteAPIs | SPBasePermissions.CreateAlerts | SPBasePermissions.EditMyUserInfo, "ContributorTitle_V2UPGRADE", "ContributorDescs_V2UPGRADE");
			UpdateCustomRolesAndProperties(rootWeb, "LockedRoleDefId_View", "StandardReaderRoleDefinitionId", SPRoleType.Reader, SPBasePermissions.ViewListItems | SPBasePermissions.OpenItems | SPBasePermissions.ViewVersions | SPBasePermissions.ViewFormPages | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.CreateSSCSite | SPBasePermissions.BrowseUserInfo | SPBasePermissions.UseClientIntegration | SPBasePermissions.UseRemoteAPIs | SPBasePermissions.CreateAlerts, "ReaderTitle_V2UPGRADE", "ReaderDesc_V2UPGRADE");
			rootWeb.Update();
		}
		catch (Exception ex)
		{
			base.Log.WarningTag(2468047u, "Error cleaning up custom roles: " + ex.Message);
		}
	}

	private void DoMySiteDocumentLibrary_UpdateSharingHintColumnToUsePrincipalCount(SPSite site)
	{
		try
		{
			SPWeb rootWeb = site.RootWeb;
			SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(rootWeb);
			RemoveEventReceiver(site.EventReceivers, "Microsoft.SharePoint.Portal.UserProfiles.MySiteDocumentLibrarySecurityEventReceiver");
			MySiteDocumentLibraryItemEventReceiver.UnregisterEventReceivers(mySiteDocumentLibrary);
			MySiteDocumentLibraryItemEventReceiver.RegisterEventReceivers(mySiteDocumentLibrary);
			foreach (SPView view in mySiteDocumentLibrary.Views)
			{
				SPViewFieldCollection viewFields = view.ViewFields;
				bool flag = false;
				if (viewFields.Exists("SharedDate"))
				{
					flag = true;
					viewFields.Delete("SharedDate");
				}
				if (viewFields.Exists("IsSharedWithGroup"))
				{
					flag = true;
					viewFields.Delete("IsSharedWithGroup");
				}
				if (viewFields.Exists("IsSharedWithGuest"))
				{
					flag = true;
					viewFields.Delete("IsSharedWithGuest");
				}
				if (flag)
				{
					view.Update();
				}
			}
			mySiteDocumentLibrary.RoleAssignments.Remove(mySiteDocumentLibrary.ParentWeb.Site.Owner);
		}
		catch (Exception ex)
		{
			base.Log.WarningTag(2468048u, "Error updating sharing hint columns to use PrincipalCount column: " + ex.Message);
		}
	}

	private void DoMySiteDocumentLibrary_UnregisterLightWeightVersioningItemEventReceiver(SPSite site)
	{
		try
		{
			SPWeb rootWeb = site.RootWeb;
			SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(rootWeb);
			if (mySiteDocumentLibrary != null)
			{
				MySiteLightWeightDocVersioningManager.UnregisterEventReceivers(mySiteDocumentLibrary);
			}
		}
		catch (Exception ex)
		{
			string output = string.Format(CultureInfo.InvariantCulture, "Error unregistering LightWeightVersioningItemEventReceiver for SPSite: {0}. Exception: {1}.", new object[2] { site.Url, ex.Message });
			base.Log.WarningTag(7341574u, output);
		}
	}

	private void DoMySiteDocumentLibrary_UnregisterMySiteDocumentLibraryItemEventReceiver(SPSite site)
	{
		try
		{
			SPWeb rootWeb = site.RootWeb;
			SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(rootWeb);
			if (mySiteDocumentLibrary != null)
			{
				MySiteDocumentLibraryItemEventReceiver.UnregisterEventReceivers(mySiteDocumentLibrary);
			}
		}
		catch (Exception ex)
		{
			string output = string.Format(CultureInfo.InvariantCulture, "Error unregistering MySiteDocumentLibraryItemEventReceiver for SPSite: {0}. Exception: {1}.", new object[2] { site.Url, ex.Message });
			base.Log.WarningTag(6689886u, output);
		}
	}

	private void DoMySiteDocumentLibrary_RemoveSharedWithMeView(SPSite site)
	{
		try
		{
			SPWeb rootWeb = site.RootWeb;
			SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(rootWeb);
			MySiteDocumentLibraryUtil.RemvoeSharedWithMeView(mySiteDocumentLibrary);
		}
		catch (Exception ex)
		{
			base.Log.WarningTag(2468049u, "Error deleting shared with me view: " + ex.Message);
		}
	}

	private void DoMySiteDocumentLibrary_RemoveGroupDocumentViews(SPSite site)
	{
		try
		{
			SPWeb rootWeb = site.RootWeb;
			SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(rootWeb);
			MySiteDocumentLibraryUtil.RemoveGroupDocumentViews(mySiteDocumentLibrary);
		}
		catch (Exception ex)
		{
			string output = string.Format(CultureInfo.InvariantCulture, "Error removing group document views from SPSite: {0}. Exception: {1}.", new object[2]
			{
				site.Url,
				ex.ToString()
			});
			ULS.SendTraceTag(7131523u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Medium, output);
			base.Log.WarningTag(7131524u, output);
		}
	}

	internal static void EnsureListIncludedInMyFilesScope(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		try
		{
			SPWeb rootWeb = site.RootWeb;
			SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(rootWeb);
			if (mySiteDocumentLibrary == null)
			{
				ULS.SendTraceTag(4863311u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}: Cannot update IncludedInMyFilesScope property for OneDrive list in web Id '{1}', template '{2}'", "MySiteDocumentLibraryUpgrader:EnsureListIncludedInMyFilesScope:Exception", rootWeb.ID, rootWeb.WebTemplateId);
			}
			else
			{
				MySiteDocumentLibraryUtil.EnsureListIncludedInMyFilesScope(mySiteDocumentLibrary);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4863312u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocumentLibraryUpgrader:EnsureListIncludedInMyFilesScope:Exception", ex.ToString());
			throw;
		}
	}

	private void DoMySiteDocumentLibrary_DeleteSharedFoldersXSLTListViewWebPart(SPSite site)
	{
		string output = string.Format(CultureInfo.InvariantCulture, "DoMySiteDocumentLibrary_DeleteSharedFoldersXSLTListViewWebPart:Started removing shared folders XSLTListViewWebPart for SPSite: {0}", new object[1] { site.Url });
		base.Log.InfoTag(5630047u, output);
		ULS.SendTraceTag(5630048u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, output);
		try
		{
			SPWeb rootWeb = site.RootWeb;
			MySiteDocumentLibraryUtil.DeleteSharedFoldersXSLTListViewWebPart(rootWeb);
			output = string.Format(CultureInfo.InvariantCulture, "DoMySiteDocumentLibrary_DeleteSharedFoldersXSLTListViewWebPart:Succeeded removing shared folder XSLTListViewWebPart for SPSite: {0}", new object[1] { site.Url });
			base.Log.InfoTag(5630049u, output);
			ULS.SendTraceTag(5630050u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, output);
		}
		catch (Exception ex)
		{
			output = string.Format(CultureInfo.InvariantCulture, "DoMySiteDocumentLibrary_DeleteSharedFoldersXSLTListViewWebPart:Error removing shared folder XSLTListViewWebPart  for SPSite: {0}, error: {1} ", new object[2] { site.Url, ex.Message });
			ULS.SendTraceTag(5630051u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, output);
			base.Log.ErrorTag(5630080u, output);
			throw;
		}
	}

	private void DoMySiteDocumentLibrary_RemoveSharedFoldersWebPart(SPSite site)
	{
		string output = string.Format(CultureInfo.InvariantCulture, "DoMySiteDocumentLibrary_RemoveSharedFoldersWebPart:Started removing shared folders webpart for SPSite: {0}", new object[1] { site.Url });
		base.Log.InfoTag(6914659u, output);
		ULS.SendTraceTag(6914688u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, output);
		try
		{
			SPWeb rootWeb = site.RootWeb;
			MySiteDocumentLibraryUtil.RemoveSharedFoldersWebPart(rootWeb);
			output = string.Format(CultureInfo.InvariantCulture, "DoMySiteDocumentLibrary_RemoveSharedFoldersWebPart:Succeeded removing shared folder webpart for SPSite: {0}", new object[1] { site.Url });
			base.Log.InfoTag(6914689u, output);
			ULS.SendTraceTag(6914690u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, output);
		}
		catch (Exception ex)
		{
			output = string.Format(CultureInfo.InvariantCulture, "DoMySiteDocumentLibrary_RemoveSharedFoldersWebPart:Error removing shared folder webpart  for SPSite: {0}, error: {1} ", new object[2] { site.Url, ex.Message });
			ULS.SendTraceTag(6914691u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, output);
			base.Log.ErrorTag(6914692u, output);
		}
	}

	private void DoMySiteDocumentLibrary_CreateSharedWithEveryoneFolder(SPSite site)
	{
		try
		{
			SPWeb rootWeb = site.RootWeb;
			SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(rootWeb);
			MySiteDocumentLibraryUtil.EnsureSharedWithEveryoneFolder(mySiteDocumentLibrary);
		}
		catch (Exception ex)
		{
			base.Log.WarningTag(2468050u, "Error creating Shared With Everyone Folder: " + ex.Message);
		}
	}

	private void DoMySiteDocumentLibrary_RepermissionSharedWithEveryoneFolder(SPSite site)
	{
		try
		{
			SPWeb rootWeb = site.RootWeb;
			SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(rootWeb);
			MySiteDocumentLibraryUtil.RepermissionSharedWithEveryoneFolder(mySiteDocumentLibrary);
		}
		catch (Exception ex)
		{
			base.Log.WarningTag(2487057u, "Error repermissioning Shared With Everyone Folder: " + ex.Message);
		}
	}

	internal static void DoMySiteDocumentLibrary_EnsureHomePage(SPSite site, SPLog log)
	{
		try
		{
			SPWeb rootWeb = site.RootWeb;
			SPFolder rootFolder = rootWeb.RootFolder;
			if (rootFolder.WelcomePage != "Documents/Forms/All.aspx")
			{
				rootFolder.WelcomePage = "Documents/Forms/All.aspx";
				rootFolder.Update();
			}
		}
		catch (Exception ex)
		{
			string output = string.Format(CultureInfo.InvariantCulture, "Error Setting HomePasge for SPSite: {0}. Exception: {1}.", new object[2]
			{
				site.ID,
				ex.ToString()
			});
			ULS.SendTraceTag(6108040u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, output);
			log.ErrorTag(6108041u, output);
			throw;
		}
	}

	private void DoMySiteDocumentLibrary_ChangeLibraryName(SPSite site)
	{
		try
		{
			SPWeb rootWeb = site.RootWeb;
			SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(rootWeb);
			if (mySiteDocumentLibrary != null)
			{
				string output = "Old MySiteDocumentLibrary name was: " + mySiteDocumentLibrary.Title;
				ULS.SendTraceTag(6862240u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Medium, output);
				base.Log.InfoTag(6862241u, output);
				mySiteDocumentLibrary.Title = SPUtility.GetLocalizedString("$Resources:core,My_Files", null, rootWeb.Language);
				mySiteDocumentLibrary.Update();
				output = "Successfully upgraded MySiteDocumentLibrary to have name: " + mySiteDocumentLibrary.Title;
				ULS.SendTraceTag(6862242u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Medium, output);
				base.Log.InfoTag(6862243u, output);
			}
			else
			{
				string output2 = "MySiteDocumentLibrary did not exist";
				ULS.SendTraceTag(6862272u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Medium, output2);
				base.Log.InfoTag(6862273u, output2);
			}
		}
		catch (Exception ex)
		{
			string output3 = string.Format(CultureInfo.InvariantCulture, "Error changing document library name for SPSite: {0}. Exception: {1}.", new object[2]
			{
				site.Url,
				ex.ToString()
			});
			ULS.SendTraceTag(6416083u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, output3);
			base.Log.ErrorTag(6416084u, output3);
		}
	}

	private static bool DoesRoleDefinitionWithNameExist(SPWeb web, string name)
	{
		bool result = false;
		try
		{
			result = web.RoleDefinitions[name] != null;
		}
		catch (SPException)
		{
		}
		return result;
	}

	private static void MigrateRoleDefinitionProperty(SPWeb web, string oldPropertyName, string newPropertyName)
	{
		if (web.AllProperties.ContainsKey(oldPropertyName))
		{
			if (!web.AllProperties.ContainsKey(newPropertyName))
			{
				web.AllProperties[newPropertyName] = web.AllProperties[oldPropertyName];
			}
			web.AllProperties.Remove(oldPropertyName);
		}
	}

	private static void RemoveEventReceiver(SPEventReceiverDefinitionCollection eventReceivers, string className)
	{
		List<SPEventReceiverDefinition> list = new List<SPEventReceiverDefinition>();
		foreach (SPEventReceiverDefinition eventReceiver in eventReceivers)
		{
			if (eventReceiver.Class.Equals(className, StringComparison.OrdinalIgnoreCase))
			{
				list.Add(eventReceiver);
			}
		}
		foreach (SPEventReceiverDefinition item in list)
		{
			item.Delete();
		}
	}

	private static void ResetRoleDefinitionIfTypeMatches(SPWeb web, SPRoleDefinition roleDefinition, SPRoleType roleType, SPBasePermissions basePermissions, string nameResourceName, string descriptionResourceName)
	{
		if (roleDefinition.Type == roleType)
		{
			roleDefinition.BasePermissions = basePermissions;
			string name = SPResource.GetString(web.UICulture, nameResourceName);
			if (!DoesRoleDefinitionWithNameExist(web, name))
			{
				roleDefinition.Name = name;
			}
			roleDefinition.Description = SPResource.GetString(web.UICulture, descriptionResourceName);
			roleDefinition.Update();
		}
	}

	private static bool TryGetCustomRoleDefinition(SPWeb web, string roleDefinitionIdPropertyName, out SPRoleDefinition roleDefinition)
	{
		roleDefinition = null;
		if (web.AllProperties.ContainsKey(roleDefinitionIdPropertyName))
		{
			int id = (int)web.AllProperties[roleDefinitionIdPropertyName];
			try
			{
				roleDefinition = web.RoleDefinitions.GetById(id);
			}
			catch (ArgumentException)
			{
			}
		}
		return roleDefinition != null;
	}

	private static void UpdateCustomRolesAndProperties(SPWeb web, string oldPropertyName, string newPropertyName, SPRoleType roleType, SPBasePermissions basePermissions, string nameResourceName, string descriptionResourceName)
	{
		SPRoleDefinition roleDefinition = null;
		if (TryGetCustomRoleDefinition(web, newPropertyName, out roleDefinition))
		{
			ResetRoleDefinitionIfTypeMatches(web, roleDefinition, roleType, basePermissions, nameResourceName, descriptionResourceName);
		}
		SPRoleDefinition roleDefinition2 = null;
		if (TryGetCustomRoleDefinition(web, oldPropertyName, out roleDefinition2) && (roleDefinition == null || roleDefinition.Id != roleDefinition2.Id))
		{
			ResetRoleDefinitionIfTypeMatches(web, roleDefinition2, roleType, basePermissions, nameResourceName, descriptionResourceName);
		}
		MigrateRoleDefinitionProperty(web, oldPropertyName, newPropertyName);
	}

	private void DoMySiteDocumentLibrary_EnsureFileSavePostProcessingEnabled(SPSite site, bool reenable)
	{
		try
		{
			SPWeb rootWeb = site.RootWeb;
			SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(rootWeb);
			if (mySiteDocumentLibrary != null)
			{
				string output = "Old MySiteDocumentLibrary.FileSavePostProcessingEnabled=" + mySiteDocumentLibrary.FileSavePostProcessingEnabled;
				ULS.SendTraceTag(7145364u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Medium, output);
				base.Log.InfoTag(7145365u, output);
				if (MySiteDocumentLibraryUtil.TryEnsureFileSavePostProcessingEnabled(mySiteDocumentLibrary, reenable))
				{
					mySiteDocumentLibrary.Update();
				}
				output = "New Value for MySiteDocumentLibrary.FileSavePostProcessingEnabled=" + mySiteDocumentLibrary.FileSavePostProcessingEnabled;
				ULS.SendTraceTag(7145366u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Medium, output);
				base.Log.InfoTag(7145367u, output);
			}
			else
			{
				string output2 = "MySiteDocumentLibrary did not exist";
				ULS.SendTraceTag(7145368u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Medium, output2);
				base.Log.InfoTag(7145369u, output2);
			}
		}
		catch (Exception ex)
		{
			string output3 = string.Format(CultureInfo.InvariantCulture, "Error changing document library name for SPSite: {0}. Exception: {1}.", new object[2]
			{
				site.Url,
				ex.ToString()
			});
			ULS.SendTraceTag(7145370u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, output3);
			base.Log.ErrorTag(7145371u, output3);
			throw;
		}
	}
}
