using System;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.UserProfiles;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class GroupFeatureReceiver : SPFeatureReceiver
{
	private const string groupsMasterPageName = "boston";

	private const string groupsMasterPageFullName = "boston.master";

	private const string groupsMasterPagePreviewName = "boston.preview";

	private SPLog m_log;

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
		ULS.SendTraceTag(3953667u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Verbose, "GroupFeatureReceiver.FeatureActivated: begin.");
		try
		{
			if (!(properties.Feature.Parent is SPWeb sPWeb))
			{
				throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_IncorrectScope));
			}
			SwitchMasterPage(sPWeb);
			string url = SPUrlUtility.CombineUrl(sPWeb.Url, SPUtility.GetLocalizedString("$Resources:core,shareddocuments_Folder", null, sPWeb.Language));
			SPList sPList = FunctionalityEnablers.TryGetList(sPWeb, url);
			AddDocumentsExtraViews(sPList);
			if (sPList != null)
			{
				sPWeb.AllProperties["GroupDocumentsUrl"] = sPList.RootFolder.Url;
				SetHomePage(sPWeb, sPList.DefaultView.Url);
			}
			AddMuiFeature(sPWeb);
			sPWeb.Update();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(3953668u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.High, "GroupFeatureReceier.FeatureActivated: failed with exception: {0}.", ex);
			throw;
		}
		ULS.SendTraceTag(3953669u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Verbose, "GroupFeatureReceiver.FeatureActivated: end.");
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		try
		{
			if (properties == null)
			{
				throw new ArgumentNullException("properties");
			}
			if (string.IsNullOrEmpty(upgradeActionName))
			{
				throw new ArgumentException("upgradeActionName");
			}
			SPFeature feature = properties.Feature;
			if (!(feature.Parent is SPWeb sPWeb))
			{
				throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "FeatureIsNotWebScope"));
			}
			switch (upgradeActionName)
			{
			case "16.0.1.0":
				ResetDefaultSiteLogoUrlIfNeeded(sPWeb);
				SwitchMasterPage(sPWeb);
				sPWeb.Update();
				break;
			case "SwitchFromWikiPageHomePage":
				SwitchFromWikiPageHomePage(sPWeb);
				break;
			case "TurnNoScriptOn":
				TurnNoScriptOn(sPWeb);
				break;
			case "RemoveMDSFeature":
				RemoveMDSFeature(sPWeb);
				break;
			case "AddMUIFeature":
				AddMuiFeature(sPWeb);
				break;
			}
		}
		catch (Exception exception)
		{
			Log.ErrorTag(5584129u, "GroupFeatureReceiver.FeatureUpgrading: failed.", exception);
			throw;
		}
	}

	private static void ResetDefaultSiteLogoUrlIfNeeded(SPWeb web)
	{
		if (!string.IsNullOrEmpty(web.SiteLogoUrl) && -1 != web.SiteLogoUrl.IndexOf("GroupDefaultLogo.200x200x24.png", StringComparison.OrdinalIgnoreCase))
		{
			web.SiteLogoUrl = null;
		}
	}

	private static void SwitchMasterPage(SPWeb web)
	{
		SPFile sPFile = null;
		bool flag = false;
		try
		{
			SPDocumentLibrary masterPageGallery = (SPDocumentLibrary)web.GetCatalog(SPListTemplateType.MasterPageCatalog);
			sPFile = AddMasterPageToGallery(web, masterPageGallery, "boston.master", "boston", "$Resources:core,MasterPage;");
			AddMasterPageToGallery(web, masterPageGallery, "boston.preview", "boston.preview", "$Resources:core,MasterPagePreview;");
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(5584130u, ULSCat.msoulscat_SPS_Group, ex, "GroupFeatureReceiver.FeatureActivated: Failed to provision Boston.master.");
			return;
		}
		if (sPFile != null)
		{
			string masterUrl = (web.CustomMasterUrl = sPFile.ServerRelativeUrl);
			web.MasterUrl = masterUrl;
			flag = true;
			ULS.SendTraceTag(5584131u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Verbose, "GroupFeatureReceiver.FeatureActivated: Successfuly reset the master url to {0}.", "boston.master");
		}
		if (!flag)
		{
			ULS.SendTraceTag(5584132u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.High, "GroupFeatureReceiver.FeatureActivated: Failed to reset the master url to {0}.", "boston.master");
		}
	}

	private static SPFile AddMasterPageToGallery(SPWeb web, SPDocumentLibrary masterPageGallery, string fullName, string name, string contentTypeResourceName)
	{
		Type type = Type.GetType(typeof(SPList).AssemblyQualifiedName.Replace(typeof(SPList).FullName, "Microsoft.SharePoint.Upgrade.SPUtility"));
		SPFile sPFile = (SPFile)type.InvokeMember("ProvisionMasterPage", BindingFlags.Static | BindingFlags.NonPublic | BindingFlags.InvokeMethod, null, null, new object[5] { web, fullName, null, null, name }, CultureInfo.InvariantCulture);
		if (sPFile != null)
		{
			SPListItem listItem = sPFile.GetListItem();
			if (listItem != null)
			{
				SPContentType sPContentType = masterPageGallery.ContentTypes[SPUtility.GetLocalizedString(contentTypeResourceName, null, web.Language)];
				if (sPContentType != null)
				{
					listItem[SPBuiltInFieldId.ContentType] = sPContentType.Name;
					listItem[SPBuiltInFieldId.ContentTypeId] = sPContentType.Id;
					listItem[SPBuiltInFieldId.UIVersion] = "16";
					listItem.SystemUpdate(incrementListItemVersion: false);
				}
			}
		}
		return sPFile;
	}

	private static void AddDocumentsExtraViews(SPList documentsLibrary)
	{
		if (documentsLibrary == null)
		{
			return;
		}
		SPViewCollection views = documentsLibrary.Views;
		checked
		{
			for (int num = views.Count - 1; num >= 0; num--)
			{
				SPView sPView = views[num];
				if (sPView.BaseViewID == "54")
				{
					sPView.Hidden = false;
					sPView.Update();
				}
			}
		}
	}

	private void SwitchFromWikiPageHomePage(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		SPList groupDocumentLibrary = GetGroupDocumentLibrary(web);
		if (groupDocumentLibrary == null)
		{
			ULS.SendTraceTag(6137686u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Unexpected, "GroupFeatureReceiver.SwitchFromWikiPageHomePage: No document library for Group {0}.", web.Url);
		}
		else
		{
			SetHomePage(web, groupDocumentLibrary.DefaultView.Url);
			RemoveWikiPageHomePage(web);
		}
	}

	private SPList GetGroupDocumentLibrary(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		string text = web.AllProperties["GroupDocumentsUrl"] as string;
		if (string.IsNullOrWhiteSpace(text))
		{
			ULS.SendTraceTag(6137687u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Unexpected, "GroupFeatureReceiver.GetGroupDocumentLibrary: No GroupDocumentsUrl for Group {0}.", web.Url);
			return null;
		}
		return FunctionalityEnablers.TryGetList(web, SPUrlUtility.CombineUrl(web.ServerRelativeUrl, text));
	}

	private void SetHomePage(SPWeb web, string url)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		SPFolder rootFolder = web.RootFolder;
		rootFolder.WelcomePage = url;
		rootFolder.Update();
	}

	private void RemoveWikiPageHomePage(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		string additionalNodes = SPUtility.GetLocalizedString("$Resources:core,WikiPageHomePageName", null, web.Language) + ".aspx";
		string strUrl = SPUrlUtility.CombineUrl("SitePages", additionalNodes);
		SPFile file = web.GetFile(strUrl);
		if (file.Exists)
		{
			file.Delete();
		}
	}

	private void TurnNoScriptOn(SPWeb web)
	{
		if (web == null)
		{
			ULS.SendTraceTag(7177859u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.High, "GroupFeatureReceiver.TurnNoScriptOn: SPWeb is null");
			throw new ArgumentNullException("web");
		}
		if (web.Site == null)
		{
			ULS.SendTraceTag(7177860u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.High, "GroupFeatureReceiver.TurnNoScriptOn: SPSite is null");
			return;
		}
		SPSite site = web.Site;
		try
		{
			ULS.SendTraceTag(7177861u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupFeatureReceiver.TurnNoScriptOn: Updating Site to have NoACP:" + site.Url);
			site.DenyPermissionsMask = SPBasePermissions.AddAndCustomizePages | site.DenyPermissionsMask;
			ULS.SendTraceTag(7177862u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupFeatureReceiver.TurnNoScriptOn: Updated Site to have NoACP:" + site.Url);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(7177863u, ULSCat.msoulscat_SPS_Group, ex, "GroupFeatureReceiver.TurnNoScriptOn: upgrade failed for " + site.Url);
			Log.ErrorTag(7177864u, "Upgrade action failed to turn NoScript on", ex);
		}
	}

	private void RemoveMDSFeature(SPWeb web)
	{
		if (web == null)
		{
			ULS.SendTraceTag(7182553u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.High, "GroupFeatureReceiver.RemoveMDSFeature: SPWeb is null");
			throw new ArgumentNullException("web");
		}
		try
		{
			ULS.SendTraceTag(7182554u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupFeatureReceiver.RemoveMDSFeature: Removing MDS feature from the Group Site:" + web.Url);
			Guid featureId = new Guid("87294c72-f260-42f3-a41b-981a2ffce37a");
			if (web.Features[featureId] != null)
			{
				web.Features.Remove(featureId, force: true);
				ULS.SendTraceTag(7182555u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupFeatureReceiver.RemoveMDSFeature: Successfully removed MDS feature from the group site: " + web.Url);
			}
			else
			{
				ULS.SendTraceTag(7182556u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupFeatureReceiver.RemoveMDSFeature: No need to remove MDS feature, it does not exist: " + web.Url);
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(7182557u, ULSCat.msoulscat_SPS_Group, ex, "GroupFeatureReceiver.RemoveMDSFeature: upgrade failed for " + web.Url);
			Log.ErrorTag(7182558u, "Upgrade action failed to remove MDS feature", ex);
		}
	}

	private void AddMuiFeature(SPWeb web)
	{
		if (web == null)
		{
			ULS.SendTraceTag(7640033u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.High, "GroupFeatureReceiver.AddMuiFeature: SPWeb is null");
			throw new ArgumentNullException("web");
		}
		try
		{
			ULS.SendTraceTag(7640034u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupFeatureReceiver.AddMuiFeature: Adding MUI feature to the Group Site:" + web.Url);
			Guid mUIWebFeatureId = MySiteConstants.MUIWebFeatureId;
			if (web.Features[mUIWebFeatureId] == null)
			{
				web.Features.Add(mUIWebFeatureId, force: true);
				ULS.SendTraceTag(7640035u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupFeatureReceiver.AddMuiFeature: Successfully added MUIWeb feature to the group site: " + web.Url);
			}
			else
			{
				ULS.SendTraceTag(7640064u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupFeatureReceiver.AddMuiFeature: No need to add MUI feature, it does exist: " + web.Url);
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(7640065u, ULSCat.msoulscat_SPS_Group, ex, "GroupFeatureReceiver.AddMuiFeature: upgrade failed for " + web.Url);
			if (Log != null)
			{
				Log.ErrorTag(7640066u, "Upgrade action failed to add MUI feature", ex);
			}
		}
	}
}
