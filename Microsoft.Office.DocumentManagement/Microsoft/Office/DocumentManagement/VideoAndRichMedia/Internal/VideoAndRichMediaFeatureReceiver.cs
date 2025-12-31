using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.DocumentManagement.DocumentSets;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.DocumentManagement.VideoSets;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.DocumentManagement.VideoAndRichMedia.Internal;

public class VideoAndRichMediaFeatureReceiver : SPFeatureReceiver
{
	private const string VideoPlayerPage = "VideoPlayerPage";

	private const string AsyncItemUpdatedEvent = "AddAsyncItemUpdatedEvent";

	private const int VideoPlayerWidth = 700;

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		ULS.SendTraceTag(1832412017u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia FeatureActivating: start");
		if (!(properties.Feature.Parent is SPSite sPSite))
		{
			ULS.SendTraceTag(1835742320u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia FeatureActivating: early return because the site is null.");
			return;
		}
		try
		{
			Guid iD = sPSite.ID;
			sPSite.ScriptSafePages.Add("videoembedplayer.aspx");
			ULS.SendTraceTag(82526u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia FeatureActivating: successfully added video embed player page to ScriptSafePages.");
			SPFeatureCollection features = sPSite.Features;
			if (features != null)
			{
				if (features[Microsoft.Office.DocumentManagement.Internal.DlcFeatureIds.DocSet] == null)
				{
					features.Add(Microsoft.Office.DocumentManagement.Internal.DlcFeatureIds.DocSet);
					ULS.SendTraceTag(1835742321u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia FeatureActivating: successfully activate DocSet feature.");
				}
				else
				{
					ULS.SendTraceTag(1835742825u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "VideoAndRichMedia FeatureActivating: no need to activate DocSet feature since it is already on.");
				}
				EnableMediaWebPart(sPSite.RootWeb, features);
			}
			using (SPSite sPSite2 = new SPSite(iD))
			{
				using SPWeb sPWeb = sPSite2.RootWeb;
				SPContentTypeCollection contentTypes = sPWeb.ContentTypes;
				SPContentType sPContentType = contentTypes[DlcContentTypeIds.VideoSet];
				if (sPContentType != null)
				{
					if (SPImportContext.Current.IsRunning)
					{
						ULS.SendTraceTag(1835742322u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia FeatureActivating: early return because the content deployment is importing.");
						return;
					}
					AddVideoPlayerPage(sPContentType, sPSite2);
					DocumentSetTemplate documentSetTemplate = DocumentSetTemplate.GetDocumentSetTemplate(sPContentType);
					documentSetTemplate.AllowedContentTypes.Add(SPBuiltInContentTypeId.Document);
					documentSetTemplate.AllowedContentTypes.Add(ContentTypeId.Video);
					documentSetTemplate.AllowedContentTypes.Add(ContentTypeId.Audio);
					documentSetTemplate.AllowedContentTypes.Add(ContentTypeId.Image);
					documentSetTemplate.Update(bPushDown: true);
					ULS.SendTraceTag(1835742826u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "VideoAndRichMedia FeatureActivating: successfully adding allowed content types.");
					CommonUtility.AddEventHandler(sPSite2.EventReceivers, AssetLibraryVideoEventReceiver.ReceiverName, typeof(AssetLibraryVideoEventReceiver), SPEventReceiverType.ListAdded, AssetLibraryVideoEventReceiver.SequenceNumber, SPEventReceiverSynchronization.Synchronous);
					ULS.SendTraceTag(106529u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia FeatureActivating: successfully add ListAdded Event Receiver.");
					CommonUtility.AddEventHandler(sPSite2.EventReceivers, VideoSetEventReceiver.ReceiverName, typeof(VideoSetEventReceiver), SPEventReceiverType.ItemAdded, VideoSetEventReceiver.SequenceNumber, SPEventReceiverSynchronization.Synchronous);
					ULS.SendTraceTag(1835742827u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia FeatureActivating: successfully add ItemAdded Event Receiver.");
					AddAsyncItemUpdatedEvent(sPSite2);
				}
			}
			using SPSite sPSite3 = new SPSite(iD);
			using SPWeb web = sPSite3.RootWeb;
			VideoSetUtility.RemoveVideoRenditionFromNewItemDropDownForAssetLibraries(web, throwOnException: false);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1832412018u, ULSCat.msoulscat_DLC_DocumentSets, ex, "VideoAndRichMedia FeatureActivating: throws exception: {0}. Stacktrace: {1}.", ex.Message, ex.StackTrace);
			throw;
		}
		ULS.SendTraceTag(1832412019u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia FeatureActivating: end");
	}

	private static void EnableMediaWebPart(SPWeb rootWeb, SPFeatureCollection features)
	{
		ProvisioningHelper.ProvisionStyleDocumentLibrary(rootWeb, createStyleSheetFolder: false, addSecuritySettings: false);
		if (features[FeatureIds.MediaWebPart] == null)
		{
			features.Add(FeatureIds.MediaWebPart);
			ULS.SendTraceTag(644385u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia FeatureActivating: successfully activated MediaWebPart feature.");
		}
		else
		{
			ULS.SendTraceTag(644386u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "VideoAndRichMedia FeatureActivating: no need to activate MediaWebPart feature since it is already on.");
		}
	}

	private static void AddVideoPlayerPage(SPContentType videosetCT, SPSite site)
	{
		string welcomePageName = DocumentSetTemplate.GetWelcomePageName(DlcContentTypeIds.VideoSet);
		byte[] file = File.ReadAllBytes(SPUtility.GetVersionedGenericSetupPath("Template\\Features\\VideoAndRichMedia\\" + welcomePageName, site.CompatibilityLevel));
		SPFolder resourceFolder = videosetCT.ResourceFolder;
		SPFile sPFile = resourceFolder.Files.Add(welcomePageName, file, overwrite: true);
		ULS.SendTraceTag(1835742323u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "VideoAndRichMedia FeatureActivating: {0} copied to {1}", welcomePageName, resourceFolder);
		using SPLimitedWebPartManager sPLimitedWebPartManager = site.RootWeb.GetLimitedWebPartManager(sPFile.Url, PersonalizationScope.Shared);
		if (sPLimitedWebPartManager.WebParts.Count > 0)
		{
			List<int> list = new List<int>(2);
			for (int i = 0; i < sPLimitedWebPartManager.WebParts.Count; i++)
			{
				if (list.Count >= list.Capacity)
				{
					break;
				}
				string iD = sPLimitedWebPartManager.WebParts[i].ID;
				if (iD.Equals("idPageMediaPlayer", StringComparison.OrdinalIgnoreCase) || iD.Equals("idAdditionalContentsWebPart", StringComparison.OrdinalIgnoreCase))
				{
					list.Add(i);
				}
			}
			if (list.Count > 0)
			{
				ULS.SendTraceTag(379075u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia FeatureActivating: Removing {0} previos OOB web-parts from {1}", list.Count, welcomePageName);
				for (int num = list.Count - 1; num >= 0; num--)
				{
					sPLimitedWebPartManager.DeleteWebPart(sPLimitedWebPartManager.WebParts[list[num]]);
				}
			}
		}
		MediaWebPart mediaWebPart = new MediaWebPart();
		mediaWebPart.ID = "idPageMediaPlayer";
		mediaWebPart.AutoPlay = true;
		mediaWebPart.ConfigureFromContext = true;
		mediaWebPart.Width = new Unit(700);
		sPLimitedWebPartManager.AddWebPart(mediaWebPart, "WebPartZone_PlayerAndSocial", 1);
		ULS.SendTraceTag(379076u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "VideoAndRichMedia FeatureActivating: MediaWebPart added to {0}", welcomePageName);
		DocumentSetContentsWebPart documentSetContentsWebPart = new DocumentSetContentsWebPart();
		documentSetContentsWebPart.ID = "idAdditionalContentsWebPart";
		sPLimitedWebPartManager.AddWebPart(documentSetContentsWebPart, "WebPartZone_Related", 2);
		ULS.SendTraceTag(379077u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "VideoAndRichMedia FeatureActivating: DocumentSetContentsWebPart added to {0}", welcomePageName);
	}

	private static void AddAsyncItemUpdatedEvent(SPSite site)
	{
		CommonUtility.AddEventHandler(site.EventReceivers, VideoSetEventReceiver.ReceiverName, typeof(VideoSetEventReceiver), SPEventReceiverType.ItemUpdated, VideoSetEventReceiver.SequenceNumber, SPEventReceiverSynchronization.Asynchronous);
		ULS.SendTraceTag(7611478u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia AddAsyncItemUpdatedEvent: successfully add ItemUpdated Event Receiver.");
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		ULS.SendTraceTag(1832412020u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia FeatureDeactivating: start");
		if (!(properties.Feature.Parent is SPSite sPSite))
		{
			ULS.SendTraceTag(1835742324u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia FeatureDeactivating: early return because the site is null.");
			return;
		}
		bool flag = false;
		try
		{
			SPContentTypeCollection contentTypes = sPSite.RootWeb.ContentTypes;
			SPContentType sPContentType = contentTypes[DlcContentTypeIds.VideoSet];
			if (sPContentType != null)
			{
				IList<SPContentTypeUsage> usages = SPContentTypeUsage.GetUsages(sPContentType);
				if (usages.Count > 0)
				{
					flag = true;
				}
			}
			if (!flag)
			{
				CommonUtility.RemoveEventHandler(sPSite.EventReceivers, VideoSetEventReceiver.ReceiverName, SPEventReceiverType.ItemAdded);
				ULS.SendTraceTag(106530u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia FeatureDeactivating: successfully remove ItemAdded Event Receiver.");
				CommonUtility.RemoveEventHandler(sPSite.EventReceivers, AssetLibraryVideoEventReceiver.ReceiverName, SPEventReceiverType.ListAdded);
				ULS.SendTraceTag(106531u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia FeatureDeactivating: successfully remove ListAdded Event Receiver.");
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1832412021u, ULSCat.msoulscat_DLC_DocumentSets, ex, "VideoAndRichMedia FeatureDeactivating: throws exception: {0}. Stacktrace: {1}.", ex.Message, ex.StackTrace);
			throw;
		}
		if (flag)
		{
			ULS.SendTraceTag(1832412022u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia FeatureDeactivating: Cannot deactivate because the Video Set content type is in use.");
			throw new SPException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.VideoAndRichMedia_VideoSetCTInUse, CultureInfo.CurrentUICulture));
		}
		ULS.SendTraceTag(1832412023u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "VideoAndRichMedia FeatureDeactivating: end");
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		CommonUtilities.ConfirmNotNullOrEmptyString(upgradeActionName, "upgradeActionName");
		SPLog instance = SPLog.GetInstance(typeof(VideoAndRichMediaFeatureReceiver));
		instance.Info("VideoAndRichMedia FeatureUpgrading: start");
		if (!(properties.Feature.Parent is SPSite site))
		{
			instance.Info("VideoAndRichMedia FeatureUpgrading: early return since the site is null.");
			return;
		}
		switch (upgradeActionName)
		{
		case "VideoPlayerPage":
			VideoPlayerPageUpgrade(site, instance);
			break;
		case "AddAsyncItemUpdatedEvent":
			AddAsyncItemUpdatedEvent(site);
			break;
		}
		instance.Info("VideoAndRichMedia FeatureUpgrading: end");
	}

	private static void VideoPlayerPageUpgrade(SPSite site, SPLog log)
	{
		SPWeb rootWeb = site.RootWeb;
		log.Info("VideoAndRichMediaFeatureUpgrade::CustomUpgradeAction::VideoPlayerPage: start");
		SPContentType sPContentType = rootWeb.ContentTypes[DlcContentTypeIds.VideoSet];
		if (sPContentType != null)
		{
			log.Info("Find web video set content type.");
			EnsureVideoRenditionContentTypeName(site, log);
			log.Info("Try to overwrite the existing Video Player Page.");
			AddVideoPlayerPage(sPContentType, site);
			log.Info("Successfully overwrite the existing Video Player Page.");
			log.Info("Try to push down the change to the child content type.");
			try
			{
				sPContentType.Update(updateChildren: true, throwOnSealedOrReadOnly: false);
			}
			catch (SPException ex)
			{
				log.Info("Expect to get the SPException about duplicate content type name. The actucal message is:" + ex.Message);
			}
			log.Info("Successfully push down the change to the child content type.");
		}
		else
		{
			log.Error("Expect to find web video set content type but cannot find it!");
		}
		log.Info("VideoAndRichMediaFeatureUpgrade::CustomUpgradeAction::VideoAndRichMedia: end");
	}

	private static void EnsureVideoRenditionContentTypeName(SPSite site, SPLog log)
	{
		SPWeb rootWeb = site.RootWeb;
		log.Info("VideoAndRichMediaFeatureUpgrade::CustomUpgradeAction::VideoPlayerPage:EnsureVideoRenditionContentTypeName start");
		SPContentType sPContentType = rootWeb.ContentTypes[ContentTypeId.Video];
		if (sPContentType != null)
		{
			try
			{
				sPContentType.Name = "$Resources:cmscore,contenttype_video_name_15;";
				sPContentType.Update(updateChildren: true, throwOnSealedOrReadOnly: false);
			}
			catch (SPException ex)
			{
				log.Info("Expect to get the SPException about duplicate content type name. The actucal message is:" + ex.Message);
			}
			SPWebCollection allWebs = site.AllWebs;
			for (int i = 0; i < allWebs.Count; i++)
			{
				using SPWeb web = allWebs[i];
				EnsureVideoRenditionContentTypeNameOnWeb(web, log);
			}
		}
		log.Info("VideoAndRichMediaFeatureUpgrade::CustomUpgradeAction::VideoAndRichMedia:EnsureVideoRenditionContentTypeName end");
	}

	private static void EnsureVideoRenditionContentTypeNameOnWeb(SPWeb web, SPLog log)
	{
		if (web == null)
		{
			return;
		}
		SPContentType webVideoCT = web.AvailableContentTypes[ContentTypeId.Video];
		if (webVideoCT == null)
		{
			return;
		}
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessLists(web.GetListsOfType(SPBaseType.DocumentLibrary), delegate(SPList list)
		{
			if (list.BaseTemplate == (SPListTemplateType)851)
			{
				EnsureVideoRenditionContentTypeNameOnList(list, log, webVideoCT);
			}
		}, delegate(SPList list, Exception e)
		{
			log.Warning(e.Message);
			return false;
		});
	}

	private static void EnsureVideoRenditionContentTypeNameOnList(SPList list, SPLog log, SPContentType webVideoCT)
	{
		if (list == null || webVideoCT == null)
		{
			return;
		}
		SPContentType sPContentType = null;
		foreach (SPContentType contentType in list.ContentTypes)
		{
			if (contentType.Parent.Id.Equals(webVideoCT.Id))
			{
				sPContentType = contentType;
				break;
			}
		}
		if (sPContentType != null)
		{
			sPContentType.Name = webVideoCT.Name;
			sPContentType.Update();
			log.Info("Successfully update the video rendition content type on the list: " + list.Title);
		}
	}
}
