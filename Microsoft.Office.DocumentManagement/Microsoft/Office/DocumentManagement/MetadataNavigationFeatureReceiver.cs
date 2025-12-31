using System.Security.Permissions;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.DocumentManagement;

/// <summary>Receives feature information about metadata navigation and filtering.</summary>
public class MetadataNavigationFeatureReceiver : SPFeatureReceiver
{
	/// <param name="receiverProperties"></param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override void FeatureActivated(SPFeatureReceiverProperties receiverProperties)
	{
		CommonUtilities.ConfirmNotNull(receiverProperties, "receiverProperties");
		CommonUtilities.ConfirmNotNull(receiverProperties.Feature, "receiverProperties.Feature");
		SPWeb web = receiverProperties.Feature.Parent as SPWeb;
		CommonActivateForRouting(web, bDeferUpdate: false);
	}

	internal static bool CommonActivateForRouting(SPWeb web, bool bDeferUpdate)
	{
		bool flag = true;
		CommonUtilities.ConfirmNotNull(web, "web");
		if (string.IsNullOrEmpty(web.CustomUploadPage))
		{
			web.CustomUploadPage = EcmCommonUrls.GetLayoutsUrl(web, EcmCommonUrls.Id.UploadExPageUrl);
			flag = true;
		}
		if (web.FileDialogPostProcessorId != DlcFeatureIds.FileDialogPostProcessor)
		{
			web.FileDialogPostProcessorId = DlcFeatureIds.FileDialogPostProcessor;
			flag = true;
		}
		if (flag && !bDeferUpdate)
		{
			web.Update();
			flag = false;
		}
		return flag;
	}

	/// <param name="receiverProperties"></param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override void FeatureDeactivating(SPFeatureReceiverProperties receiverProperties)
	{
	}

	/// <param name="properties"></param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	/// <param name="properties"></param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigationFeatureReceiver" /> object.</summary>
	public MetadataNavigationFeatureReceiver()
	{
	}
}
