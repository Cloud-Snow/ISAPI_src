using System;
using System.Web;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

public class ManageLinks : ProfileAdminPage
{
	protected ManageLinksControl manageLinksControl;

	protected StringValue PageHeader;

	protected StringValue PageTitle;

	protected StringValue PageDescription;

	protected override void OnLoad(EventArgs e)
	{
		switch ((linksType)(SPRequestParameterUtility.TryGetValue<int?>(HttpContext.Current.Request, "LinksType") ?? 2))
		{
		case linksType.PersonalSites:
			PageTitle.LocId = LocStringId.ManageLinks_PersonalSiteLinks_ListTitle;
			PageHeader.LocId = LocStringId.ManageLinks_PersonalSiteLinks_ListTitle;
			PageDescription.LocId = LocStringId.ManageLinks_PersonalSiteLinks_ListDescription;
			break;
		case linksType.Personalization:
			PageTitle.LocId = LocStringId.ManageLinks_PersonalizationLinks_ListTitle;
			PageHeader.LocId = LocStringId.ManageLinks_PersonalizationLinks_ListTitle;
			PageDescription.LocId = LocStringId.ManageLinks_PersonalizationLinks_ListDescription;
			break;
		case linksType.Published:
			PageTitle.LocId = LocStringId.ManageLinks_PublishedLinks_ListTitle;
			PageHeader.LocId = LocStringId.ManageLinks_PublishedLinks_ListTitle;
			PageDescription.LocId = LocStringId.ManageLinks_PublishedLinks_ListDescription;
			break;
		}
	}

	public ManageLinks()
	{
	}
}
