using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

public class ManageUserProfileServiceApplicationCentralAdmin : ManageUserProfileServiceApplicationBase
{
	protected FeatureLinkSections Sections;

	public ManageUserProfileServiceApplicationCentralAdmin()
	{
	}

	private void Page_Load(object sender, EventArgs e)
	{
		if (null != ProfileAdminPage.CurrentApplication && Sections != null)
		{
			try
			{
				SPPartitionOptions partitionOptions = SPServiceApplicationUtilities.GetPartitionOptions(ProfileAdminPage.CurrentApplication);
				if (SPPartitionOptions.UniquePartitionPerSubscription == partitionOptions)
				{
					Sections.Location = "Microsoft.SharePoint.ManageUserProfileServiceApplication.ManageUserProfileServiceApplicationHoster";
				}
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(1647601008u, ULSCat.msoulscat_SPS_UserProfiles, ex, "ManageUserProfileServiceApplication: Failed to set the correct links based on Hosting mode.");
			}
		}
		if (!Page.IsPostBack)
		{
			SetPageStrings();
		}
		TestProxyConnection();
	}
}
