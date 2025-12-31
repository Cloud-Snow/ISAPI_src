using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Portal.SiteDirectory;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class SitesListFeatureHandler : SPFeatureReceiver
{
	private const string MicrosoftPortalAssembly = "Microsoft.SharePoint.Portal, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c";

	private static Guid featureGuid = new Guid("{A311BF68-C990-4da3-89B3-88989A3D7721}");

	public static Guid FeatureGuid => featureGuid;

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ErrorUtils_ExceptionMessage_NullString), "properties");
		}
		if (properties.Feature == null)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ErrorUtils_ExceptionMessage_NullString), "properties.Feature");
		}
		if (!(properties.Feature.Parent is SPWeb { Lists: var lists } sPWeb))
		{
			return;
		}
		SPList sPList = null;
		bool flag = false;
		sPList = SiteDirectoryUtil.GetSiteDirectoryList(sPWeb);
		if (sPList == null)
		{
			string localizedString = SPUtility.GetLocalizedString("$Resources:spscore,SitesOnet_SitesList_Title;", null, sPWeb.Language);
			string localizedString2 = SPUtility.GetLocalizedString("$Resources:spscore,SitesOnet_SitesList_Description;", null, sPWeb.Language);
			Guid uniqueID = lists.Add(localizedString, localizedString2, "SitesList", "", 300, "");
			sPList = lists[uniqueID];
		}
		try
		{
			if (sPList != null)
			{
				string localizedString3 = SPUtility.GetLocalizedString("$Resources:spscore,SetupMySite;", null, sPWeb.Language);
				string value = StringUtils.ConcatUrls(sPWeb.ServerRelativeUrl, "_layouts/mysite.aspx?Redirect=1") + ", " + SPUtility.GetLocalizedString("$Resources:spscore,SetupMySite;", null, sPWeb.Language);
				string localizedString4 = SPUtility.GetLocalizedString("$Resources:spscore,SitesList_TopTasks_Text;", null, sPWeb.Language);
				SPListItem sPListItem = sPList.AddItem();
				sPListItem["Title"] = localizedString3;
				sPListItem["URL"] = value;
				sPListItem["TasksAndTools"] = localizedString4;
				if (sPList.DoesUserHavePermissions(SPBasePermissions.ApproveItems))
				{
					sPListItem.ModerationInformation.Status = SPModerationStatusType.Approved;
				}
				sPListItem.Update();
				SPEventReceiverDefinitionCollection eventReceivers = sPList.EventReceivers;
				SPEventReceiverDefinition sPEventReceiverDefinition = eventReceivers.Add();
				sPEventReceiverDefinition.Name = "Sites List Event Reciever";
				sPEventReceiverDefinition.Type = SPEventReceiverType.FieldAdded;
				sPEventReceiverDefinition.Assembly = "Microsoft.SharePoint.Portal, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c";
				sPEventReceiverDefinition.Class = "Microsoft.SharePoint.Portal.SitesListEventReciever";
				sPEventReceiverDefinition.SequenceNumber = 1100;
				sPEventReceiverDefinition.Update();
			}
		}
		catch (ArgumentException)
		{
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}
}
