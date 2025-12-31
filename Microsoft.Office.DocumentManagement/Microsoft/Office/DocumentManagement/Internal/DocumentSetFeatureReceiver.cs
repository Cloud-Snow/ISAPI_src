using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using Microsoft.Office.DocumentManagement.DocumentSets;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.DocumentManagement.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class DocumentSetFeatureReceiver : SPFeatureReceiver
{
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		ULS.SendTraceTag(892694837u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "DocumentSet FeatureActivating: start");
		if (!(properties.Feature.Parent is SPSite sPSite))
		{
			return;
		}
		try
		{
			if (DocumentId.IsFeatureEnabled(sPSite) && DocumentId.IsAssignmentEnabled(sPSite))
			{
				DocumentId.EnableAssignment(sPSite, string.Empty, fEnable: true, fScheduleAssignment: false, fOverwriteExistingIds: false, fDocsetCtUpdateOnly: true);
			}
			using SPSite sPSite2 = new SPSite(sPSite.ID);
			using SPWeb sPWeb = sPSite2.RootWeb;
			SPContentTypeCollection contentTypes = sPWeb.ContentTypes;
			SPContentType sPContentType = contentTypes[DlcContentTypeIds.DocumentSet];
			if (sPContentType != null)
			{
				if (SPImportContext.Current.IsRunning)
				{
					return;
				}
				string welcomePageName = DocumentSetTemplate.GetWelcomePageName(DlcContentTypeIds.DocumentSet);
				byte[] file = File.ReadAllBytes(SPUtility.GetVersionedGenericSetupPath("Template\\Features\\DocumentSet\\" + welcomePageName, sPSite2.CompatibilityLevel));
				SPFolder resourceFolder = sPContentType.ResourceFolder;
				SPFile sPFile = resourceFolder.Files.Add(welcomePageName, file, overwrite: true);
				ULS.SendTraceTag(892694888u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet FeatureActivating: {0} copied to {1}", welcomePageName, resourceFolder);
				DocumentSetTemplate documentSetTemplate = DocumentSetTemplate.GetDocumentSetTemplate(sPContentType);
				documentSetTemplate.AllowedContentTypes.Add(SPBuiltInContentTypeId.Document);
				CommonUtility.AddEventHandler(sPContentType, "DocumentSet ItemUpdated", typeof(DocumentSetEventReceiver), SPEventReceiverType.ItemUpdated, 100, SPEventReceiverSynchronization.Synchronous);
				CommonUtility.AddEventHandler(sPContentType, "DocumentSet ItemAdded", typeof(DocumentSetItemsEventReceiver), SPEventReceiverType.ItemAdded, 100, SPEventReceiverSynchronization.Synchronous);
				CommonUtility.AddEventHandler(sPContentType, "DocumentSet ItemAdding", typeof(DocumentSetItemsEventReceiver), SPEventReceiverType.ItemAdding, 100, SPEventReceiverSynchronization.Synchronous);
				CommonUtility.AddEventHandler(sPContentType, "DocumentSet ItemUpdating", typeof(DocumentSetItemsEventReceiver), SPEventReceiverType.ItemUpdating, 100, SPEventReceiverSynchronization.Synchronous);
				documentSetTemplate.Update(bPushDown: true);
				using SPLimitedWebPartManager sPLimitedWebPartManager = sPWeb.GetLimitedWebPartManager(sPFile.Url, PersonalizationScope.Shared);
				ImageWebPart imageWebPart = new ImageWebPart();
				imageWebPart.ImageLink = "/_layouts/images/docset_welcomepage_big.png";
				sPLimitedWebPartManager.AddWebPart(imageWebPart, "WebPartZone_TopLeft", 1);
				ULS.SendTraceTag(930445874u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet FeatureActivating: ImageWebPart added to the welcome page");
				string url = sPWeb.Url + "/_catalogs/wp/documentsetproperties.dwp";
				string fileAsString = sPWeb.GetFileAsString(url);
				System.Web.UI.WebControls.WebParts.WebPart webPart;
				using (StringReader input = new StringReader(fileAsString))
				{
					XmlTextReader xmlTextReader = new XmlTextReader(input);
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					webPart = sPLimitedWebPartManager.ImportWebPart(xmlTextReader, out var errorMessage);
					if (webPart == null)
					{
						throw new WebPartPageUserException(errorMessage);
					}
					webPart.ID = "idDocSetPropertiesWebPart";
				}
				sPLimitedWebPartManager.AddWebPart(webPart, "WebPartZone_Top", 2);
				ULS.SendTraceTag(892694891u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet FeatureActivating: documentsetproperties.dwp added to the welcome page");
				string url2 = sPWeb.Url + "/_catalogs/wp/documentsetcontents.dwp";
				string fileAsString2 = sPWeb.GetFileAsString(url2);
				System.Web.UI.WebControls.WebParts.WebPart webPart2;
				using (StringReader input2 = new StringReader(fileAsString2))
				{
					XmlTextReader reader = new XmlTextReader(input2);
					webPart2 = sPLimitedWebPartManager.ImportWebPart(reader, out var errorMessage2);
					if (webPart2 == null)
					{
						throw new WebPartPageUserException(errorMessage2);
					}
					webPart2.ID = "idDocSetContentsWebPart";
				}
				sPLimitedWebPartManager.AddWebPart(webPart2, "WebPartZone_CenterMain", 2);
				ULS.SendTraceTag(892694892u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet FeatureActivating: documentsetcontents.dwp added to the welcome page");
			}
			else
			{
				ULS.SendTraceTag(892694897u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet FeatureActivating: Document Set content type missing.");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(892695092u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet FeatureActivating: throws exception: {0}. Stacktrace: {1}.", ex.Message, ex.StackTrace);
			throw;
		}
		ULS.SendTraceTag(892695094u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "DocumentSet FeatureActivating: end");
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		ULS.SendTraceTag(845380149u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "DocumentSet FeatureDeactivating: start");
		if (!(properties.Feature.Parent is SPSite sPSite))
		{
			return;
		}
		bool flag = false;
		try
		{
			SPContentTypeCollection contentTypes = sPSite.RootWeb.ContentTypes;
			SPContentType sPContentType = contentTypes[DlcContentTypeIds.DocumentSet];
			if (sPContentType != null)
			{
				IList<SPContentTypeUsage> usages = SPContentTypeUsage.GetUsages(sPContentType);
				if (usages.Count > 0)
				{
					flag = true;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(943092341u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet FeatureDeactivating: throws exception: {0}. Stacktrace: {1}.", ex.Message, ex.StackTrace);
		}
		if (flag)
		{
			ULS.SendTraceTag(845380150u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "DocumentSet FeatureDeactivating: Cannot deactivate because the Document Set content type is in use.");
			throw new SPException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSet_DocSetCTInUse, CultureInfo.CurrentUICulture));
		}
		ULS.SendTraceTag(845380193u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "DocumentSet FeatureDeactivating: end");
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}
}
