using System;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

public class ManageUserProfileServiceApplicationTenantAdmin : ManageUserProfileServiceApplicationBase
{
	public ManageUserProfileServiceApplicationTenantAdmin()
	{
	}

	private void Page_Init(object sender, EventArgs e)
	{
		base.ApplicationId = Guid.Empty.ToString();
	}

	private void Page_Load(object sender, EventArgs e)
	{
		TestProxyConnection();
	}
}
