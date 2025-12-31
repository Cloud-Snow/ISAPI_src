using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal;

public class SPBaseWebFeatureReceiver : SPFeatureReceiver
{
	public override void FeatureActivated(SPFeatureReceiverProperties receiverProperties)
	{
		if (receiverProperties != null && receiverProperties.Feature != null && receiverProperties.Feature.Parent is SPWeb sPWeb && string.IsNullOrEmpty(sPWeb.CustomUploadPage))
		{
			sPWeb.CustomUploadPage = "/" + SPUtility.GetLayoutsFolder(sPWeb) + "/UploadEx.aspx";
			sPWeb.Update();
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties receiverProperties)
	{
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}
}
