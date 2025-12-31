namespace Microsoft.SharePoint.Publishing.Navigation;

/// <summary>Options that specify where the provider should get its SPNavigationNode links from and which include or hide settings to respect.</summary>
public enum PortalNavigationType
{
	/// <summary>Include SPNavigationNodes from navigation in the TopNavigationBar collection of SharePoint Foundation; respect global inheritance and include or hide settings.</summary>
	Global,
	/// <summary>Include SPNavigationNodes from navigation in the QuickLaunch collection in Microsoft SharePoint Foundation; respect current inheritance settings and include or hide settings.</summary>
	Current,
	/// <summary>Use global navigation if the Web site does not inherit its global navigation, use current navigation if the Web site does inherit its global navigation.</summary>
	Combined
}
