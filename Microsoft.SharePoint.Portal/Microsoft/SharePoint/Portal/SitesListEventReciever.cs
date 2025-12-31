using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Portal.SiteDirectory;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class SitesListEventReciever : SPListEventReceiver
{
	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	public override void FieldAdded(SPListEventProperties properties)
	{
		if (properties == null)
		{
			return;
		}
		SPList list = properties.List;
		SPView sPView = null;
		SPView sPView2 = null;
		if (list != null)
		{
			foreach (SPView view in list.Views)
			{
				if (view != null)
				{
					if (view.Title.Equals(SiteDirectoryUtil.CategoriesViewDisplayName, StringComparison.OrdinalIgnoreCase))
					{
						sPView = view;
					}
					if (view.Title.Equals(SiteDirectoryUtil.GetCaptureViewDisplayName(SiteDirectoryUtil.SiteDirWebLanguage), StringComparison.OrdinalIgnoreCase))
					{
						sPView2 = view;
					}
				}
			}
			if (sPView != null)
			{
				sPView.ViewFields.Add(properties.FieldName);
				sPView.Update();
			}
			if (sPView2 != null)
			{
				sPView2.ViewFields.Add(properties.FieldName);
				sPView2.Update();
			}
		}
		base.FieldAdded(properties);
	}
}
