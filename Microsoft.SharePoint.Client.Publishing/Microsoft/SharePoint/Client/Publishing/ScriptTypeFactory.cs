using System;
using Microsoft.SharePoint.Client.Publishing.Navigation;

namespace Microsoft.SharePoint.Client.Publishing;

public class ScriptTypeFactory : IScriptTypeFactory
{
	public IFromJson CreateObjectFromScriptType(string scriptType, ClientRuntimeContext context)
	{
		if (scriptType == null)
		{
			throw new ArgumentNullException("scriptType");
		}
		return scriptType switch
		{
			"SP.Publishing.AddinPlugin" => new AddinPlugin(context, null), 
			"SP.Publishing.AddinSettings" => new AddinSettings(context, null), 
			"SP.Publishing.CustomizableString" => new CustomizableString(context, null), 
			"SP.Publishing.Navigation.NavigationTerm" => new NavigationTerm(context, null), 
			"SP.Publishing.Navigation.NavigationTermCollection" => new NavigationTermCollection(context, null), 
			"SP.Publishing.Navigation.NavigationTermProviderNameCollection" => new NavigationTermProviderNameCollection(context, null), 
			"SP.Publishing.Navigation.NavigationTermSet" => new NavigationTermSet(context, null), 
			"SP.Publishing.Navigation.NavigationTermSetItem" => new NavigationTermSetItem(context, null), 
			"SP.Publishing.Navigation.NavigationTermSetView" => new NavigationTermSetView(context, null), 
			"SP.Publishing.PublishingPage" => new PublishingPage(context, null), 
			"SP.Publishing.PublishingSite" => new PublishingSite(context, null), 
			"SP.Publishing.PublishingWeb" => new PublishingWeb(context, null), 
			"SP.Publishing.ScheduledItem" => new ScheduledItem(context, null), 
			"SP.Publishing.Navigation.StandardNavigationSettings" => new StandardNavigationSettings(context, null), 
			"SP.Publishing.VariationLabel" => new VariationLabel(context, null), 
			"SP.Publishing.Variations" => new Variations(context, null), 
			"SP.Publishing.Navigation.WebNavigationSettings" => new WebNavigationSettings(context, (ObjectPath)null), 
			"SP.Publishing.DesignPackageInfo" => new DesignPackageInfo(), 
			"SP.Publishing.ImageRendition" => new ImageRendition(), 
			"SP.Publishing.PageLayoutCreationInformation" => new PageLayoutCreationInformation(), 
			"SP.Publishing.PublishingPageInformation" => new PublishingPageInformation(), 
			_ => null, 
		};
	}
}
