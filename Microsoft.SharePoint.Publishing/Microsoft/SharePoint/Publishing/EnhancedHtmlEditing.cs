using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Replaces the SharePoint Content Editor Web Part rich-text editor with a more comprehensive version.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class EnhancedHtmlEditing : SPFeatureReceiver
{
	private const string EnhancedHtmlEditingScript = "<script type='text/javascript' language='JavaScript' src='/_layouts/HtmlEditor.js'></script>";

	/// <summary>Activates the enhanced HTML editing feature.</summary>
	/// <param name="receiverProperties">An object that specifies the properties of the receiver for the activation.</param>
	public override void FeatureActivated(SPFeatureReceiverProperties receiverProperties)
	{
		ULS.SendTraceTag(913322091u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "EnhancedHtmlEditing FeatureActivated: start");
		SPWebService contentService = SPWebService.ContentService;
		contentService.AlternateContentEditorScript = "<script type='text/javascript' language='JavaScript' src='/_layouts/HtmlEditor.js'></script>";
		ULS.SendTraceTag(913322092u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "EnhancedHtmlEditing FeatureActivated: start update");
		SPWebService.ContentService.Update();
		ULS.SendTraceTag(913322093u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "EnhancedHtmlEditing FeatureActivated: end");
	}

	/// <summary>Deactivates the enhanced HTML editing feature.</summary>
	/// <param name="properties">An object that specifies the properties of the receiver for the deactivation.</param>
	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(913322094u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "EnhancedHtmlEditing FeatureDeactivated: start");
		SPWebService contentService = SPWebService.ContentService;
		if (contentService.AlternateContentEditorScript == "<script type='text/javascript' language='JavaScript' src='/_layouts/HtmlEditor.js'></script>")
		{
			contentService.AlternateContentEditorScript = "";
		}
		ULS.SendTraceTag(913322095u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "EnhancedHtmlEditing FeatureDeactivated: start update");
		SPWebService.ContentService.Update();
		ULS.SendTraceTag(913322096u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "EnhancedHtmlEditing FeatureDeactivated: end");
	}

	/// <summary>Installs the enhanced HTML editing feature.</summary>
	/// <param name="properties">An object that specifies the properties of the receiver for the installation.</param>
	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>Uninstalls the enhanced HTML editing feature.</summary>
	/// <param name="properties">An object that specifies the properties of the receiver for the deinstallation.</param>
	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.EnhancedHtmlEditing" /> object.</summary>
	public EnhancedHtmlEditing()
	{
	}
}
