using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Sets the Welcome Page URL for Windows SharePoint Services Web sites.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPWikiWelcomeFeatureReceiver : SPFeatureReceiver
{
	/// <summary>An event that occurs when a feature is activated for a particular object.</summary>
	/// <param name="properties">An <see cref="SPFeatureReceiverProperties" /> object.</param>
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		SPWeb sPWeb = (SPWeb)properties.Feature.Parent;
		SPFolder rootFolder = sPWeb.RootFolder;
		rootFolder.WelcomePage = SPUtility.GetLocalizedString("$Resources:core,WikiWebLibPages_Folder;/$Resources:core,WikiPageHomePageName;.aspx", "core", sPWeb.Language);
		rootFolder.Update();
	}

	/// <summary>An event that occurs when a feature is deactivated for a particular object.</summary>
	/// <param name="properties">An <see cref="SPFeatureReceiverProperties" /> object.</param>
	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>An event that occurs when a feature is installed for a particular object.</summary>
	/// <param name="properties">An <see cref="SPFeatureReceiverProperties" /> object.</param>
	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>An event that occurs when a feature is uninstalled for a particular object.</summary>
	/// <param name="properties">An <see cref="SPFeatureReceiverProperties" /> object.</param>
	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>Instantiates a new instance of the class that creates a new receiver.</summary>
	public SPWikiWelcomeFeatureReceiver()
	{
	}
}
