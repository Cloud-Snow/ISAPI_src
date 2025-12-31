using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy.ContentTypeSync.Internal;

internal sealed class MetadataHubFeatureReceiver : SPFeatureReceiver
{
	private static readonly Guid PublishActionFeatureId = new Guid("DD903064-C9D8-4718-B4E7-8AB9BD039FFF");

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		if (!(properties.Feature.Parent is SPSite sPSite))
		{
			throw new InvalidOperationException();
		}
		SPWeb currentWeb = sPSite.RootWeb;
		ULS.SendTraceTag(947482987u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Activating MetadataHub feature");
		CultureUtility.RunWithWebCulture(currentWeb, delegate
		{
			EnsureCabListExists(currentWeb);
			EnsureLogList(currentWeb, isApplicationLog: true);
		});
		currentWeb.Properties["MetadataHubPreviousToken"] = currentWeb.CurrentChangeToken.ToString();
		currentWeb.Properties.Update();
		ULS.SendTraceTag(947482988u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Activating MetadataPublish feature on the root web");
		if (currentWeb.Features[PublishActionFeatureId] == null)
		{
			currentWeb.Features.Add(PublishActionFeatureId);
			ULS.SendTraceTag(947482989u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Activated MetadataPublish feature on the root web");
		}
		ULS.SendTraceTag(947482990u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Activated MetadataHub feature");
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		if (!(properties.Feature.Parent is SPSite { RootWeb: var rootWeb }))
		{
			throw new InvalidOperationException();
		}
		ULS.SendTraceTag(947482991u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Deactivating MetadataHub feature");
		SyndicationUtility.RemoveList(rootWeb, "PackageList");
		SyndicationUtility.RemoveList(rootWeb, "ContentTypeAppLog");
		if (rootWeb.Properties.ContainsKey("MetadataHubPreviousToken"))
		{
			rootWeb.Properties.Remove("MetadataHubPreviousToken");
			rootWeb.Properties.Update();
		}
		ULS.SendTraceTag(947482992u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Removing MetadataPublish feature from the root web");
		if (rootWeb.Features[PublishActionFeatureId] != null)
		{
			rootWeb.Features.Remove(PublishActionFeatureId);
			ULS.SendTraceTag(947483191u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Removed MetadataPublish feature from the root web");
		}
		ULS.SendTraceTag(947483238u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Deactivated MetadataHub feature");
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		if (properties != null && properties.Feature != null && properties.Feature.Parent is SPSite site && !string.IsNullOrEmpty(upgradeActionName) && upgradeActionName.Equals("RepublishContentTypes"))
		{
			ULS.SendTraceTag(6676823u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Republishing content types on upgrade");
			RepublishContentTypes(site);
			ULS.SendTraceTag(6676824u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Finished republishing content types");
		}
	}

	private static void EnsureCabListExists(SPWeb rootWeb)
	{
		SPList sPList = HubConstants.GetPackageList(rootWeb);
		if (sPList == null)
		{
			Guid uniqueId = rootWeb.Lists.Add("PackageList", Resources.GetString("CabListDescription"), SPListTemplateType.GenericList);
			sPList = rootWeb.Lists.GetList(uniqueId, fetchMetadata: false);
			sPList.Title = Resources.GetString("CabListTitle");
			sPList.Hidden = true;
			sPList.AllowDeletion = false;
			sPList.Update();
		}
		else
		{
			bool flag = false;
			if (!sPList.Hidden)
			{
				sPList.Hidden = true;
				flag = true;
			}
			if (sPList.AllowDeletion)
			{
				sPList.AllowDeletion = false;
				flag = true;
			}
			if (flag)
			{
				sPList.Update();
			}
		}
		SyndicationUtility.AddFieldIfNotExisting(sPList, HubConstants.FieldIdStoreId, "StoreId", Resources.GetString("FieldDisplayNameStoreId"), SPFieldType.Guid, isRequired: true);
		SyndicationUtility.AddFieldIfNotExisting(sPList, HubConstants.FieldIdStoreName, "StoreName", Resources.GetString("FieldDisplayNameStoreName"), SPFieldType.Text, isRequired: true);
		SyndicationUtility.AddFieldIfNotExisting(sPList, HubConstants.FieldIdPackageType, "PackageType", Resources.GetString("FieldDisplayNamePackageType"), SPFieldType.Guid, isRequired: true);
		SyndicationUtility.AddFieldIfNotExisting(sPList, HubConstants.FieldIdPackageId, "PackageId", Resources.GetString("FieldDisplayNamePackageId"), SPFieldType.Text, isRequired: true, isIndexed: true);
		SyndicationUtility.AddFieldIfNotExisting(sPList, HubConstants.FieldIdUnpublished, "Unpublished", Resources.GetString("FieldDisplayNameUnpublished"), SPFieldType.Boolean, isRequired: true);
		RemoveViewField(sPList, SPBuiltInFieldId.LinkTitle);
		SetupListSecurity(sPList);
	}

	internal static void EnsureLogList(SPWeb rootWeb, bool isApplicationLog)
	{
		SPList sPList = SyndicationUtility.GetLogList(rootWeb, isApplicationLog);
		if (sPList == null)
		{
			string url = (isApplicationLog ? "lists/ContentTypeAppLog" : "lists/ContentTypeSyncLog");
			string description = (isApplicationLog ? Resources.GetString("ApplicationLogListDescription") : Resources.GetString("SubscriberLogListDescription"));
			string title = (isApplicationLog ? "$Resources:osrvcore,ContentTypeApplicationErrorLog;" : "$Resources:osrvcore,ContentTypeSyncErrorLog;");
			Guid uniqueId = rootWeb.Lists.Add(title, description, url, Guid.Empty.ToString(), 100, null);
			sPList = rootWeb.Lists.GetList(uniqueId, fetchMetadata: false);
			sPList.Hidden = true;
			sPList.AllowDeletion = false;
			sPList.Update();
		}
		else
		{
			bool flag = false;
			if (!sPList.Hidden)
			{
				sPList.Hidden = true;
				flag = true;
			}
			if (sPList.AllowDeletion)
			{
				sPList.AllowDeletion = false;
				flag = true;
			}
			if (flag)
			{
				sPList.Update();
			}
		}
		if (isApplicationLog)
		{
			SyndicationUtility.AddFieldIfNotExisting(sPList, HubConstants.FieldIdStoreId, "StoreId", "$Resources:osrvcore,TaxFieldDisplayNameStoreId;", SPFieldType.Guid, isRequired: true);
			SyndicationUtility.AddFieldIfNotExisting(sPList, HubConstants.FieldIdStoreName, "StoreName", "$Resources:osrvcore,TaxFieldDisplayNameStoreName;", SPFieldType.Text, isRequired: true);
			SyndicationUtility.AddFieldIfNotExisting(sPList, HubConstants.FieldIdSubscriberSiteUrl, "SiteUrl", "$Resources:osrvcore,TaxFieldDisplayNameSubscriberSiteUrl;", SPFieldType.URL, isRequired: true);
		}
		SyndicationUtility.AddFieldIfNotExisting(sPList, SyndicationUtility.FieldIdPublishedObjectName, "PublishedObjectName", "$Resources:osrvcore,TaxFieldDisplayNamePublishedObjectName;", SPFieldType.Text, isRequired: false);
		SyndicationUtility.AddFieldIfNotExisting(sPList, SyndicationUtility.FieldIdFailureStage, "Failure Stage", "$Resources:osrvcore,TaxFieldDisplayNameFailureStage;", SPFieldType.Text, isRequired: true);
		SyndicationUtility.AddFieldIfNotExisting(sPList, SyndicationUtility.FieldIdFailureMessage, "Failure Message", "$Resources:osrvcore,TaxFieldDisplayNameFailureMessage;", SPFieldType.Text, isRequired: true);
		SyndicationUtility.AddFieldIfNotExisting(sPList, SyndicationUtility.FieldIdFailureTime, "Failure Time", "$Resources:osrvcore,TaxFieldDisplayNameFailureTime;", SPFieldType.DateTime, isRequired: true);
		SetupListSecurity(sPList);
	}

	private static void SetupListSecurity(SPList list)
	{
		ULS.SendTraceTag(1668965431u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Setting up list security for list {0}", list.Title);
		bool flag = false;
		if (!list.HasUniqueRoleAssignments)
		{
			list.BreakRoleInheritance(copyRoleAssignments: false);
			flag = true;
		}
		if (list.EnableFolderCreation)
		{
			list.EnableFolderCreation = false;
			flag = true;
		}
		if (list.AllowEveryoneViewItems)
		{
			list.AllowEveryoneViewItems = false;
			flag = true;
		}
		if (list.AnonymousPermMask64 != SPBasePermissions.EmptyMask)
		{
			list.AnonymousPermMask64 = SPBasePermissions.EmptyMask;
			flag = true;
		}
		if (flag)
		{
			list.Update();
			ULS.SendTraceTag(1668965432u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Updated security for list {0}", list.Title);
		}
		else
		{
			ULS.SendTraceTag(1701262442u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "No need to update security for list {0}", list.Title);
		}
	}

	private static void RemoveViewField(SPList list, Guid fieldGuid)
	{
		SPField sPField = null;
		try
		{
			sPField = list.Fields[fieldGuid];
		}
		catch (ArgumentException)
		{
			sPField = null;
		}
		if (sPField != null)
		{
			SPView defaultView = list.DefaultView;
			SPViewFieldCollection viewFields = defaultView.ViewFields;
			if (viewFields.Exists(sPField.InternalName))
			{
				viewFields.Delete(sPField);
			}
			defaultView.Update();
		}
	}

	private static void RepublishContentTypes(SPSite site)
	{
		try
		{
			ContentTypePublisher contentTypePublisher = new ContentTypePublisher(site);
			foreach (SPContentType contentType in site.RootWeb.ContentTypes)
			{
				if (contentTypePublisher.IsPublished(contentType))
				{
					ULS.SendTraceTag(6676826u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Republishing content type " + contentType.Id);
					contentTypePublisher.Publish(contentType);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6676827u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Exception while republishing content types during hub feature upgrade: {0}", ex.ToString());
		}
	}
}
