using System;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Publishing.WebControls;

internal class CombinedBasePermissions
{
	private SPBasePermissions rootSitePermissions;

	private SPBasePermissions currentSitePermissions;

	private SPBasePermissions currentListPermissions;

	private SPBasePermissions currentListItemPermissions;

	internal SPBasePermissions ListItemPermissions => currentListItemPermissions;

	internal SPBasePermissions ListPermissions => currentListPermissions;

	internal SPBasePermissions SitePermissions => currentSitePermissions;

	internal SPBasePermissions RootSitePermissions => rootSitePermissions;

	internal CombinedBasePermissions()
	{
		SPContext current = SPContext.Current;
		ICacheManager managerForContextSite = CacheManagerFactory.GetManagerForContextSite();
		if (current == null || managerForContextSite == null || managerForContextSite.ObjectFactory == null)
		{
			return;
		}
		if (current.Site != null)
		{
			SPWeb rootWeb = current.Site.RootWeb;
			if (rootWeb != null)
			{
				try
				{
					ICachedArea cachedArea = managerForContextSite.ObjectFactory.CreateObject(PublishingWeb.GetPublishingWeb(current.Web));
					if (cachedArea != null)
					{
						while (cachedArea.ParentID != null)
						{
							cachedArea = managerForContextSite.ObjectFactory.CreateObjectFromID(cachedArea.ParentID, NodeTypes.Area, SPContext.Current.Web) as ICachedArea;
						}
					}
					if (cachedArea != null)
					{
						rootSitePermissions = cachedArea.GetEffectivePermissions(current.Web);
					}
					else
					{
						rootSitePermissions = rootWeb.EffectiveBasePermissions;
					}
				}
				catch (NullReferenceException)
				{
				}
			}
		}
		ICachedArea cachedArea2 = managerForContextSite.ObjectFactory.CreateObject(PublishingWeb.GetPublishingWeb(current.Web));
		if (current.Web != null)
		{
			currentSitePermissions = cachedArea2.GetEffectivePermissions(current.Web);
		}
		if (current.List != null)
		{
			if (!current.List.HasUniqueRoleAssignments)
			{
				currentListPermissions = currentSitePermissions;
			}
			else
			{
				currentListPermissions = current.List.EffectiveBasePermissions;
			}
		}
		else
		{
			currentListPermissions = SPBasePermissions.EmptyMask;
		}
		if (current != null && current.ContextPageInfo != null && current.ContextPageInfo.BasePermissions.HasValue)
		{
			currentListItemPermissions = current.ContextPageInfo.BasePermissions.Value;
			return;
		}
		if (current.ListItem != null)
		{
			try
			{
				if (current.ListItem.ID > 0)
				{
					currentListItemPermissions = current.ListItem.EffectiveBasePermissions;
				}
				else if (current.ListItem.File != null)
				{
					currentListItemPermissions = current.ListItem.File.ParentFolder.Item.EffectiveBasePermissions;
				}
				else
				{
					currentListItemPermissions = currentListPermissions;
				}
				return;
			}
			catch (NullReferenceException)
			{
				currentListItemPermissions = currentListPermissions;
				return;
			}
		}
		currentListItemPermissions = SPBasePermissions.EmptyMask;
	}
}
