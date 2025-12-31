using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Sharing;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class MySiteDocumentLibraryFeatureReceiver : SPFeatureReceiver
{
	private const int MySiteWebTemplateID = 21;

	private const string Guid_MySiteDocumentLibraryFeatureID = "E9C0FF81-D821-4771-8B4C-246AA7E5E9EB";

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

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		try
		{
			ULS.SendTraceTag(1111389u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "MySiteDocLib:MySiteDocumentLibraryFeatureReceiver.FeatureActivated: Activating My Site Document Library Feature");
			if (properties == null)
			{
				throw new ArgumentNullException("properties");
			}
			SPSite sPSite = properties.Feature.Parent as SPSite;
			SPWeb rootWeb = sPSite.RootWeb;
			if (rootWeb == null)
			{
				throw new InvalidOperationException("Feature has no parent.");
			}
			if (rootWeb.WebTemplateId != 21)
			{
				throw new InvalidOperationException("Not a personal site.");
			}
			SPFeatureActivationPhase effectiveFeatureActivationPhase = SPFeatureActivationContext.Current.GetEffectiveFeatureActivationPhase(new Guid("E9C0FF81-D821-4771-8B4C-246AA7E5E9EB"));
			SPList sPList = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(rootWeb);
			if (sPList == null || effectiveFeatureActivationPhase != SPFeatureActivationPhase.CopyingSiteFromSiteMaster)
			{
				sPList = InitializeMySiteDocumentLibrary(rootWeb, sPList);
			}
			if (effectiveFeatureActivationPhase != SPFeatureActivationPhase.CreatingSiteMaster)
			{
				InitializeMySiteDocumentLibraryPhase2(rootWeb, sPList);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1680917u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibraryFeatureReceiver.FeatureActivated:Exception", ex.ToString());
			throw;
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1111390u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Verbose, "MySiteDocLib:MySiteDocumentLibraryFeatureReceiver.FeatureDeactivating: Deactivating My Site Document Library Feature");
	}

	private SPList InitializeMySiteDocumentLibrary(SPWeb web, SPList myDocLib)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web", "SPWeb argument cannot be null.");
		}
		Log.InfoTag(2467980u, "Begin InitializeMySiteDocumentLibrary [SPWeb Url=" + web.Url + "]");
		if (myDocLib == null)
		{
			Log.InfoTag(2467981u, "Creating new My Documents library [SPWeb Url=" + web.Url + "]");
			string uniqueLibraryUrl = MySiteDocumentLibraryUtil.GetUniqueLibraryUrl(web, "Documents");
			int templateType = 700;
			string docTemplateType = "121";
			SPListTemplate.QuickLaunchOptions quickLaunchOptions = SPListTemplate.QuickLaunchOptions.Off;
			string title = "$Resources:core,My_Files";
			Guid uniqueId = web.Lists.Add(title, "", uniqueLibraryUrl, "E9C0FF81-D821-4771-8B4C-246AA7E5E9EB", templateType, docTemplateType, quickLaunchOptions);
			web.AllProperties["c_MySiteMyDocumentsListId"] = uniqueId.ToString();
			web.Update();
			myDocLib = web.Lists.GetList(uniqueId, fetchMetadata: true);
			if (myDocLib == null)
			{
				throw new InvalidOperationException("My Documents library creation failed.");
			}
			try
			{
				Log.InfoTag(2467982u, "Begin AddMyDocumentsHomePageWebPart [SPWeb Url=" + web.Url + "]");
				MySiteDocumentLibraryUtil.AddMyDocumentsHomePageWebPart(web);
				Log.InfoTag(2467983u, "End AddMyDocumentsHomePageWebPart [SPWeb Url=" + web.Url + "]");
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1680918u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibraryFeatureReceiver.InitializeMySiteDocumentLibrary:AddMyDocumentsHomePageWebPart:Exception", ex.ToString());
			}
		}
		MySiteDocumentLibraryUtil.SetDocLibVersioning(myDocLib, throwOnError: false);
		MySiteDocumentLibrarySharingFeedEventReceiver.RegisterEventReceiver(web);
		try
		{
			Log.InfoTag(2467984u, "Begin SetDocumentSharingEnabled [SPWeb Url=" + web.Url + "]");
			SPDocumentSharingManager.SetDocumentSharingEnabled(myDocLib, enabled: true);
			Log.InfoTag(2467985u, "End SetDocumentSharingEnabled [SPWeb Url=" + web.Url + "]");
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1680919u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibraryFeatureReceiver.InitializeMySiteDocumentLibrary:SetDocumentSharingEnabled:Exception", ex2.ToString());
			throw;
		}
		try
		{
			MySiteDocumentLibraryUtil.AddSharedWithMeViewWebPart(myDocLib);
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(1881286u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibraryFeatureReceiver.InitializeMySiteDocumentLibrary:AddSharedWithMeViewWebPart:Exception", ex3.ToString());
			throw;
		}
		MySiteDocumentLibraryUtil.EnsureListIncludedInMyFilesScope(myDocLib);
		try
		{
			Log.InfoTag(7145360u, "Begin set FileSavePostProcessingEnabled=true for document library of SPWeb: " + web.Url);
			if (MySiteDocumentLibraryUtil.TryEnsureFileSavePostProcessingEnabled(myDocLib, reenable: false))
			{
				myDocLib.Update();
			}
			Log.InfoTag(7145361u, "Completed set FileSavePostProcessingEnabled=true for document library of SPWeb: " + web.Url);
		}
		catch (Exception ex4)
		{
			string output = string.Format(CultureInfo.InvariantCulture, "Error changing document library name for SPWeb: {0} to update FileSaveProcessingEnabled. Exception: {1}.", new object[2]
			{
				web.Url,
				ex4.ToString()
			});
			ULS.SendTraceTag(7145362u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, output);
			Log.ErrorTag(7145363u, output);
			throw;
		}
		Log.InfoTag(2467986u, "End InitializeMySiteDocumentLibrary [SPWeb Url=" + web.Url + "]");
		return myDocLib;
	}

	private void InitializeMySiteDocumentLibraryPhase2(SPWeb web, SPList myDocLib)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (myDocLib == null)
		{
			throw new ArgumentNullException("myDocLib");
		}
		Log.InfoTag(5574924u, "Begin InitializeMySiteDocumentLibraryPhase2 [SPWeb Url=" + web.Url + "]");
		MySiteDocumentLibraryUtil.ResetListPermissions(myDocLib, allowGuestAccess: true);
		MySiteDocumentLibraryUpgrader.DoMySiteDocumentLibrary_EnsureHomePage(web.Site, Log);
		try
		{
			MySiteDocumentLibraryUtil.EnsureSharedWithEveryoneFolder(myDocLib);
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.StopProvisioningSharedWithEveryoneFolder))
			{
				using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SharedWithEveryoneFolderProvisioningDecision", TaggingUtilities.ReserveTag(8001677u), TaggingUtilities.ReserveTag(8001678u), TaggingUtilities.ReserveTag(8001679u));
				try
				{
					SPSite site = web.Site;
					if (site != null && !SPCollaborationTypesHelper.GetProvisionSharedWithEveryoneFolderSetting(site.SiteSubscription))
					{
						using SPReliabilityMonitor sPReliabilityMonitor2 = new SPReliabilityMonitor("DoNotProvisionSharedWithEveryoneFolder", TaggingUtilities.ReserveTag(8001680u), TaggingUtilities.ReserveTag(8001681u), TaggingUtilities.ReserveTag(8001682u));
						try
						{
							MySiteDocumentLibraryUtil.DeleteSharedWithEveryoneFolder(myDocLib);
							sPReliabilityMonitor2.Success();
						}
						catch (Exception ex)
						{
							sPReliabilityMonitor2.UnexpectedFailure(ex);
							throw;
						}
					}
					sPReliabilityMonitor.Success();
				}
				catch (Exception ex2)
				{
					sPReliabilityMonitor.UnexpectedFailure(ex2);
					throw;
				}
			}
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(2359834u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "{0}:{1}", "MySiteDocLib:MySiteDocumentLibraryFeatureReceiver.InitializeMySiteDocumentLibraryPhase2:EnsureSharedWithEveryoneFolder:Exception", ex3.ToString());
			throw;
		}
		Log.InfoTag(5574925u, "End InitializeMySiteDocumentLibraryPhase2 [SPWeb Url=" + web.Url + "]");
	}
}
