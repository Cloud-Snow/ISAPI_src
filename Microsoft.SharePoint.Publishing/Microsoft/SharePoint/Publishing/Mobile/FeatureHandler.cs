using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Design;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Publishing.Mobile;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class FeatureHandler : SPFeatureReceiver
{
	private const string UpgradeActionReplaceChannelNameFieldWithTitleField = "ReplaceChannelNameFieldWithTitleField";

	private const string UpgradeActionReRegisterEventHandlers = "ReRegisterEventHandlers";

	private static SPBasePermissions approveOrManagePermissions = SPBasePermissions.ApproveItems | SPBasePermissions.ManageLists | SPBasePermissions.ManageSubwebs | SPBasePermissions.ManageWeb;

	public override void FeatureActivated(SPFeatureReceiverProperties receiverProperties)
	{
		CommonUtilities.ConfirmNotNull(receiverProperties, "receiverProperties");
		CommonUtilities.ConfirmNotNull(receiverProperties.Feature, "receiverProperties.Feature");
		ULS.SendTraceTag(104064u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Publishing Mobile Feature activation event handled.");
		try
		{
			SPSite currentSite = receiverProperties.Feature.Parent as SPSite;
			CmsSecurityUtilities.RunWithWebCulture(currentSite.RootWeb, delegate
			{
				CommonUtilities.ConfirmNotCentralAdminWebApp(currentSite.RootWeb);
				ULS.SendTraceTag(104065u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "Calling HandlePublishingMobileActivation() on site '{0}'.", currentSite.Url);
				HandlePublishingMobileActivation(currentSite);
				ULS.SendTraceTag(104066u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "HandlePublishingMobileActivation() completed successfully on site '{0}'.", currentSite.Url);
			});
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(104067u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Publishing Mobile Feature activation failed. Exception: {0}.", ex.ToString());
			throw;
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties receiverProperties)
	{
		CommonUtilities.ConfirmNotNull(receiverProperties, "receiverProperties");
		CommonUtilities.ConfirmNotNull(receiverProperties.Feature, "receiverProperties.Feature");
		CommonUtilities.ConfirmNotNull(receiverProperties.Feature.Parent, "receiverProperties.Feature.Parent");
		ULS.SendTraceTag(104068u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Publishing Mobile Feature deactivation event handled.");
		try
		{
			SPSite currentSite = receiverProperties.Feature.Parent as SPSite;
			CmsSecurityUtilities.RunWithWebCulture(currentSite.RootWeb, delegate
			{
				DeviceChannelEventReceiver.Unregister(Utilities.GetMobileChannelsList(currentSite.RootWeb), currentSite.Url);
				ULS.SendTraceTag(104069u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "DeviceChannelEventReceiver.Unregister() completed successfully on site '{0}'.", currentSite.Url);
			});
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(104070u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Publishing Mobile Feature activation failed. Exception: {0}.", ex.ToString());
			throw;
		}
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(104071u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Publishing Mobile feature installing.");
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(104072u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Publishing Mobile feature uninstalling.");
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		CommonUtilities.ConfirmNotNull(upgradeActionName, "upgradeActionName");
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		CommonUtilities.ConfirmNotNull(properties.Feature.Parent, "properties.Feature.Parent");
		ULS.SendTraceTag(911442u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Starting Publishing Mobile Feature upgrade.");
		SPSite sPSite = properties.Feature.Parent as SPSite;
		SPWeb rootWeb = sPSite.RootWeb;
		SPLog instance = SPLog.GetInstance(typeof(FeatureHandler));
		instance.Info("UpgradeAction for site '{0}': fetching the device channel list.", sPSite.Url);
		SPList mobileChannelsList = Utilities.GetMobileChannelsList(rootWeb);
		switch (upgradeActionName)
		{
		case "ReplaceChannelNameFieldWithTitleField":
			ULS.SendTraceTag(911443u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Publishing Mobile Feature UpgradeActionReplaceChannelNameFieldWithTitleField started for '{0}'.", sPSite.Url);
			instance.Info("UpgradeActionReplaceChannelNameFieldWithTitleField for site '{0}': replacing channel name field with title field, and deleting channel name field.", sPSite.Url);
			SwitchFromChannelNameFieldToTitleField(mobileChannelsList);
			instance.Info("UpgradeActionReplaceChannelNameFieldWithTitleField for site '{0}': adding the channel alias field to the list.", sPSite.Url);
			EnsureChannelAliasFieldExistsInDeviceChannelsList(mobileChannelsList, instance);
			instance.Info("UpgradeActionReplaceChannelNameFieldWithTitleField for site '{0}': updating the AllItems view.", sPSite.Url);
			EnsureDeviceChannelsListDefaultViewConfiguration(mobileChannelsList);
			instance.Info("UpgradeActionReplaceChannelNameFieldWithTitleField for site '{0}' is successfully finished.", sPSite.Url);
			ULS.SendTraceTag(911444u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Publishing Mobile Feature UpgradeActionReplaceChannelNameFieldWithTitleField successfully finished for '{0}'.", sPSite.Url);
			break;
		case "ReRegisterEventHandlers":
			ULS.SendTraceTag(1061411u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Publishing Mobile Feature UpgradeActionReRegisterEventHandlers started for '{0}'.", sPSite.Url);
			instance.Info("UpgradeActionReRegisterEventHandlers for site '{0}' is started.", sPSite.Url);
			DeviceChannelEventReceiver.RegisterIfNeeded(mobileChannelsList);
			instance.Info("UpgradeActionReRegisterEventHandlers for site '{0}' is successfully finished.", sPSite.Url);
			ULS.SendTraceTag(1061440u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Publishing Mobile Feature UpgradeActionReRegisterEventHandlers successfully finished for '{0}'.", sPSite.Url);
			break;
		}
		ULS.SendTraceTag(1061441u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Publishing Mobile Feature upgrade has ended.");
	}

	private static void EnsureDeviceChannelsListContentTypes(SPList deviceChannelsList)
	{
		SPContentTypeCollection contentTypes = deviceChannelsList.ContentTypes;
		CommonUtilities.ConfirmNotNull(contentTypes, "contentTypes");
		List<SPContentTypeId> list = new List<SPContentTypeId>(contentTypes.Count);
		foreach (SPContentType item in contentTypes)
		{
			if (item.Parent == null || !item.Parent.Id.IsChildOf(ContentTypeId.DeviceChannels))
			{
				list.Add(item.Id);
			}
		}
		foreach (SPContentTypeId item2 in list)
		{
			contentTypes[item2].Delete();
		}
	}

	private static void EnsureDeviceChannelsListSettings(SPList deviceChannelsList)
	{
		deviceChannelsList.AllowDeletion = false;
		deviceChannelsList.EnableVersioning = false;
		deviceChannelsList.EnableAttachments = false;
		deviceChannelsList.EnableFolderCreation = false;
		deviceChannelsList.ForceCheckout = false;
		deviceChannelsList.Hidden = true;
		deviceChannelsList.NoCrawl = true;
		deviceChannelsList.RootWebOnly = true;
		deviceChannelsList.Update();
	}

	private static bool HasApproveOrManagePermission(SPRoleAssignment roleAssignment)
	{
		bool result = false;
		foreach (SPRoleDefinition roleDefinitionBinding in roleAssignment.RoleDefinitionBindings)
		{
			if ((roleDefinitionBinding.BasePermissions & approveOrManagePermissions) != 0)
			{
				result = true;
				break;
			}
		}
		return result;
	}

	private static void RemoveAllRoleAssignments(SPList list)
	{
		SPRoleAssignmentCollection roleAssignments = list.RoleAssignments;
		checked
		{
			for (int num = roleAssignments.Count - 1; num >= 0; num--)
			{
				roleAssignments.Remove(num);
			}
		}
	}

	private static void CopyRelatedRoleAssignments(SPList masterPageGallery, SPList deviceChannelsList)
	{
		SPRoleAssignmentCollection roleAssignments = masterPageGallery.RoleAssignments;
		foreach (SPRoleAssignment item in roleAssignments)
		{
			if (HasApproveOrManagePermission(item) || item.Member.Name.Equals(Resources.GetString("GroupNameHierarchyManagers")))
			{
				deviceChannelsList.RoleAssignments.Add(item);
			}
		}
	}

	private static void EnsureDeviceChannelsListPermissionSettings(SPList deviceChannelsList, SPList masterPageGallery)
	{
		deviceChannelsList.BreakRoleInheritance(copyRoleAssignments: false);
		RemoveAllRoleAssignments(deviceChannelsList);
		CopyRelatedRoleAssignments(masterPageGallery, deviceChannelsList);
	}

	private static void AddDefaultListItem(SPList deviceChannelsList)
	{
		if (deviceChannelsList.ItemCount == 0)
		{
			SPListItem sPListItem = deviceChannelsList.AddItem();
			sPListItem[FieldId.Title] = Resources.GetString(ResourceFileType.Templates, "defaultchannel_name");
			sPListItem[FieldId.ChannelAlias] = DeviceChannel.DefaultChannelAlias;
			sPListItem[FieldId.ChannelDescription] = Resources.GetString(ResourceFileType.Templates, "defaultchannel_description");
			sPListItem[FieldId.UserAgentSubstrings] = " ";
			sPListItem[FieldId.ChannelIsActive] = true;
			sPListItem[FieldId.ChannelPriority] = 0;
			sPListItem.Update();
		}
		else
		{
			ULS.SendTraceTag(104073u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "DeviceChannels list is not empty. Skipping the addition of the default channel.");
		}
	}

	private static void EnsureChannelAliasFieldExistsInDeviceChannelsList(SPList deviceChannelsList, SPLog upgradeLog)
	{
		if (!deviceChannelsList.Fields.Contains(FieldId.ChannelAlias))
		{
			ULS.SendTraceTag(911445u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Channel Alias field is not found on the device channels list; adding ...");
			upgradeLog.Info("Channel Alias field is not found on the device channels list; adding ...");
			SPWeb parentWeb = deviceChannelsList.ParentWeb;
			if (parentWeb.Fields.Contains(FieldId.ChannelAlias))
			{
				upgradeLog.Info("Channel Alias field is found on the web; adding to the list ...");
				deviceChannelsList.Fields.Add(parentWeb.Fields[FieldId.ChannelAlias]);
			}
			else
			{
				ULS.SendTraceTag(911446u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Channel Alias field is not found on the web, cannot add to the Device Channels list.");
			}
			upgradeLog.Info("Channel Alias field is successfully added to the device channels list.");
			ULS.SendTraceTag(911447u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Channel Alias field is successfully added to the device channels list.");
		}
	}

	private static void EnsureDeviceChannelsListDefaultViewConfiguration(SPList deviceChannelsList)
	{
		SPView defaultView = deviceChannelsList.DefaultView;
		SPViewFieldCollection viewFields = defaultView.ViewFields;
		viewFields.DeleteAll();
		viewFields.Add(deviceChannelsList.Fields[FieldId.ChannelIsActive]);
		viewFields.Add(deviceChannelsList.Fields[FieldId.Title]);
		viewFields.Add(deviceChannelsList.Fields[FieldId.ChannelAlias]);
		viewFields.Add(deviceChannelsList.Fields[FieldId.ChannelDescription]);
		defaultView.Query = "<OrderBy><FieldRef Name=\"ChannelPriority\" Ascending=\"false\"></FieldRef><FieldRef Name=\"Created\" Ascending=\"true\"></FieldRef></OrderBy>";
		defaultView.Update();
	}

	private static void RemoveDeviceChannelMappingsContentTypeFromMasterPageGallery(SPList masterPageGallery)
	{
		CommonUtilities.RemoveContentTypeFromMasterPageGalleryNewMenu(masterPageGallery, ContentTypeId.DeviceChannelMappings);
	}

	private static void UpdateTitleFieldDisplayName(SPList masterPageGallery)
	{
		SPField sPField = masterPageGallery.Fields[SPBuiltInFieldId.Title];
		sPField.Title = Resources.GetString(ResourceFileType.Templates, "column_channelname_displayname");
		sPField.Update();
	}

	private static void AddMappingsFile(SPWeb web)
	{
		new MasterPageMappingsFile(web, isElevatedWeb: true);
	}

	private static void HandlePublishingMobileActivation(SPSite site)
	{
		CommonUtilities.ConfirmNotNull(site.RootWeb, "site.RootWeb");
		SPList mobileChannelsList = Utilities.GetMobileChannelsList(site.RootWeb);
		SPList catalog = site.RootWeb.GetCatalog(SPListTemplateType.MasterPageCatalog);
		CommonUtilities.ConfirmNotNull(mobileChannelsList, "deviceChannelsList");
		CommonUtilities.ConfirmNotNull(catalog, "masterPageGallery");
		EnsureDeviceChannelsListContentTypes(mobileChannelsList);
		EnsureDeviceChannelsListSettings(mobileChannelsList);
		EnsureDeviceChannelsListPermissionSettings(mobileChannelsList, catalog);
		EnsureDeviceChannelsListDefaultViewConfiguration(mobileChannelsList);
		AddDefaultListItem(mobileChannelsList);
		RemoveDeviceChannelMappingsContentTypeFromMasterPageGallery(catalog);
		UpdateTitleFieldDisplayName(mobileChannelsList);
		SetNameFieldDescription(mobileChannelsList);
		AddMappingsFile(site.RootWeb);
		Microsoft.SharePoint.Publishing.Design.FeatureHandler.CreateDeviceChannelsView(site.RootWeb, mobileChannelsList);
		DeviceChannelEventReceiver.RegisterIfNeeded(mobileChannelsList);
	}

	private static void SetNameFieldDescription(SPList deviceChannelsList)
	{
		SPFieldCollection fields = deviceChannelsList.Fields;
		SPField sPField = fields[FieldId.Title];
		sPField.Description = "$Resources:cmscore,column_channelname_description;";
		sPField.Update();
	}

	private static void SwitchFromChannelNameFieldToTitleField(SPList deviceChannelsList)
	{
		SPFieldCollection fields = deviceChannelsList.Fields;
		SPField sPField = fields[FieldId.ChannelName];
		sPField.AllowDeletion = true;
		sPField.Sealed = false;
		sPField.Delete();
		SPField sPField2 = fields[FieldId.Title];
		sPField2.Required = true;
		sPField2.Hidden = false;
		sPField2.Title = "$Resources:cmscore,column_channelname_displayname;";
		sPField2.Update();
	}
}
