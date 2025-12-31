using System;
using System.Threading;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Internal.UI;
using Microsoft.Office.Server.UserProfiles;

namespace Microsoft.SharePoint.Yammer.CodeBehind;

public class YammerConfiguration : GlobalAdminPageBase
{
	protected Button btnActivate;

	protected Button btnDeactivate;

	protected override void OnLoad(EventArgs e)
	{
		try
		{
			if (Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy != null && Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.ApplicationProxies.Count == 0)
			{
				btnDeactivate.Visible = false;
				btnActivate.Visible = false;
			}
			else if (!IsYammerEnabledForAllUPAProxiesOnFarm())
			{
				btnActivate.Text = StringResourceManager.GetString("ActivateYammer_ButtonText");
				btnActivate.ToolTip = StringResourceManager.GetString("ActivateYammer_ToolTip");
				btnActivate.Click += btnActivate_Click;
				btnDeactivate.Visible = false;
			}
			else
			{
				btnDeactivate.Text = StringResourceManager.GetString("DeactivateYammer_ButtonText");
				btnDeactivate.ToolTip = StringResourceManager.GetString("DeactivateYammer_ToolTip");
				btnDeactivate.Click += btnDeactivate_Click;
				btnActivate.Visible = false;
			}
		}
		catch (UserProfileApplicationNotAvailableException ex)
		{
			btnDeactivate.Visible = false;
			btnActivate.Visible = false;
			ULS.SendTraceTag(3146969u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Failed to check Yammer switch with exception: {0}", ex.Message);
		}
		base.OnLoad(e);
	}

	private static bool IsYammerEnabledForAllUPAProxiesOnFarm()
	{
		bool result = true;
		if (Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy != null)
		{
			foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxy applicationProxy in Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.ApplicationProxies)
			{
				if (applicationProxy != null && !applicationProxy.YammerEnabled)
				{
					result = false;
				}
			}
		}
		else
		{
			result = false;
		}
		return result;
	}

	private void btnDeactivate_Click(object sender, EventArgs e)
	{
		ToggleYammerSwitch(enable: false);
	}

	private void btnActivate_Click(object sender, EventArgs e)
	{
		ToggleYammerSwitch(enable: true);
	}

	private void ToggleYammerSwitch(bool enable)
	{
		if (!(Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy != null))
		{
			return;
		}
		using SPLongOperation sPLongOperation = new SPLongOperation(this);
		sPLongOperation.Begin();
		foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxy applicationProxy in Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.ApplicationProxies)
		{
			if (applicationProxy != null)
			{
				applicationProxy.UpdateYammerSwitch(enable);
			}
		}
		Thread.Sleep(15000);
		if (HttpContext.Current != null && HttpContext.Current.Request != null)
		{
			sPLongOperation.End(HttpContext.Current.Request.Path);
		}
	}
}
