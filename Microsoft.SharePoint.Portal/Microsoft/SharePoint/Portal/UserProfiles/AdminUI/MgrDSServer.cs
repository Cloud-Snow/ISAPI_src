using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Portal.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class MgrDSServer : ProfileAdminPage
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public MgrDSServer()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		string value = SPRequestParameterUtility.GetValue<string>(base.Request, "__ActionDomain__", SPRequestParameterSource.Form);
		if (value != null && value.Trim().Length > 0)
		{
			string value2 = SPRequestParameterUtility.GetValue<string>(base.Request, "__Action__", SPRequestParameterSource.Form);
			if (value2 != null && value2.Trim().Length > 0)
			{
				switch (value2)
				{
				case "Edit":
				case "EditConnectionFilters":
				{
					string value3 = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ApplicationID");
					string text = "?" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", value3) + "&" + SPHttpUtility.UrlKeyValueEncode("dn", value);
					if (value2.Equals("EditConnectionFilters"))
					{
						AdminUIGlobal.Redirect(this, "EditConnectionFilters.aspx" + text);
					}
					else
					{
						AdminUIGlobal.Redirect(this, "EditDSServer.aspx" + text);
					}
					break;
				}
				case "Delete":
					DeleteDC(value);
					break;
				}
			}
		}
		base.OnInit(e);
	}

	private void DeleteDC(string strDNtoDelete)
	{
		try
		{
			UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
			using (DS.getRevertedSecurityContextIfUnderWebContext())
			{
				UserProfileConfigManager userProfileConfigManager = new UserProfileConfigManager(currentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
				ConnectionManager connectionManager = userProfileConfigManager.ConnectionManager;
				connectionManager[strDNtoDelete].Delete();
			}
		}
		catch (UnauthorizedAccessException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_ActionAccessDenied_Text;
		}
		catch (NoJobServerException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_NoJobServerEntry_Text;
		}
		catch (ImportInProgressException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_ImportInProgress_NoUpdateAllowedError_Text;
		}
		catch (Exception ex4)
		{
			ULS.SendTraceTag(929593653u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MgrDSServer.DeleteDC(): {0}.", ex4);
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_MgrDSServer_DELETE_DC_FAILE_Text;
		}
	}
}
