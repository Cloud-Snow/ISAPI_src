using System;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.Portal.WebControls;

public sealed class MySiteRedirectWebPart : WebPartLoc
{
	protected override void OnPreRender(EventArgs e)
	{
		IPersonalPage personalPage = Page as IPersonalPage;
		if (personalPage == null)
		{
			ULS.SendTraceTag(5572682u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Not personal page for mysite redirect webpart");
		}
		CreatePersonalSpace.MySiteRedirect(Page, personalPage.PersonalSite, personalPage.PersonalWeb, "AllDocuments");
		base.OnPreRender(e);
	}
}
