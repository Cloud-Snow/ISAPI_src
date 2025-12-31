using System;
using System.Collections.Generic;
using System.Net;
using System.ServiceModel;
using System.ServiceModel.Security;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;
using Microsoft.Office.SharePoint.ClientExtensions.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.TenantSecureStoreAdministration;

public class ManageSSSvcApplication : SSSAdminBasePage, IPostBackEventHandler
{
	protected PageLevelError pageLevelError;

	protected Label pageLevelErrorLabel;

	protected TargetApplicationsSection TargetApplicationsSection;

	private Dictionary<string, NGenWrapper<bool>> ribbonCommandsForSSSvc;

	private string proxyName;

	protected Panel SSSRibbonHolder;

	protected string ProxyName
	{
		get
		{
			if (string.IsNullOrEmpty(proxyName))
			{
				try
				{
					if (null != base.CurrentProxy)
					{
						proxyName = base.CurrentProxy.Name;
					}
				}
				catch (SPException)
				{
					proxyName = string.Empty;
				}
			}
			return proxyName;
		}
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		SPRibbon current = SPRibbon.GetCurrent(this);
		if (current == null && SSSRibbonHolder != null)
		{
			SPRibbon child = new SPRibbon();
			SSSRibbonHolder.Controls.Add(child);
			SPPageManager child2 = new SPPageManager();
			SSSRibbonHolder.Controls.Add(child2);
			current = SPRibbon.GetCurrent(this);
			if (current == null)
			{
				ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "Ribbon couldn't be added to the current page.");
				return;
			}
		}
		ribbonCommandsForSSSvc = SSSAdminHelper.PopulateRibbonCommands();
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		SPRibbon current = SPRibbon.GetCurrent(this);
		if (current != null)
		{
			SSSAdminHelper.InitializeRibbon(current, Page);
			current.TrimById("Ribbon.SSSvcAdmin.PermissionManagement");
			current.TrimById("Ribbon.SSSvcAdmin.KeyManagement");
			SSSAdminHelper.SetRibbonClientData(Page, ribbonCommandsForSSSvc, IsPartitioned: true, null);
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		try
		{
			base.OnLoad(e);
			if (!Page.IsPostBack)
			{
				TargetApplicationsSection.IsTenantAdmin = true;
			}
			TargetApplicationsSection.CurrentProxy = base.CurrentProxy;
			InitializeGridView();
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "Error occured while getting the default Secure Store Application proxy. Error message: {0}.", ex.Message);
			if (SPUtility.ContextCompatibilityLevel == 14)
			{
				pageLevelError.ErrorText = ex.Message;
			}
			else
			{
				pageLevelErrorLabel.Text = ex.Message;
			}
			ConfigureRibbonButtons(RibbonConfigurationType.DisableAll);
		}
	}

	private void InitializeGridView()
	{
		try
		{
			string errorMessage;
			PrerequisiteStatus prerequisiteStatus = SSSAdminHelper.EnsurePrerequisite(base.CurrentProxy, out errorMessage);
			if (prerequisiteStatus == PrerequisiteStatus.noMasterkey)
			{
				if (SPUtility.ContextCompatibilityLevel == 14)
				{
					pageLevelError.ErrorText = errorMessage;
				}
				else
				{
					pageLevelErrorLabel.Text = errorMessage;
				}
				ConfigureRibbonButtons(RibbonConfigurationType.NeedToGenerateOrRefreshKey);
				return;
			}
			IList<TargetApplication> applications = base.CurrentProxy.GetApplications();
			TargetApplicationsSection.TargetApplications = applications;
			if (applications.Count > 0)
			{
				ConfigureRibbonButtons(RibbonConfigurationType.HasItem);
			}
			else
			{
				ConfigureRibbonButtons(RibbonConfigurationType.HasNoItem);
			}
		}
		catch (SecureStoreException ex)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Error occured while managing Secure Store Application. Error message: {0}.", ex.Message);
			if (SPUtility.ContextCompatibilityLevel == 14)
			{
				pageLevelError.ErrorText = ex.Message;
			}
			else
			{
				pageLevelErrorLabel.Text = ex.Message;
			}
			ConfigureRibbonButtons(RibbonConfigurationType.DisableAll);
		}
		catch (SecurityNegotiationException ex2)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Error occured while managing Secure Store Application. Error message: {0}.", ex2.Message);
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
		catch (FaultException ex3)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Error occured while managing Secure Store Application. Error message: {0}.", ex3.Message);
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
		catch (CommunicationException ex4)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Error occured while managing Secure Store Application. Error message: {0}.", ex4.ToString());
			if (SPUtility.ContextCompatibilityLevel == 14)
			{
				pageLevelError.ErrorText = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding");
			}
			else
			{
				pageLevelErrorLabel.Text = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding");
			}
			ConfigureRibbonButtons(RibbonConfigurationType.DisableAll);
		}
		catch (WebException ex5)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Error occured while managing Secure Store Application. Error message: {0}.", ex5.Message);
			if (SPUtility.ContextCompatibilityLevel == 14)
			{
				pageLevelError.ErrorText = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding");
			}
			else
			{
				pageLevelErrorLabel.Text = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding");
			}
			ConfigureRibbonButtons(RibbonConfigurationType.DisableAll);
		}
		catch (SPException ex6)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Error occured while managing Secure Store Application. Error message: {0}.", ex6.Message);
			if (SPUtility.ContextCompatibilityLevel == 14)
			{
				pageLevelError.ErrorText = ex6.Message;
			}
			else
			{
				pageLevelErrorLabel.Text = ex6.Message;
			}
			ConfigureRibbonButtons(RibbonConfigurationType.DisableAll);
		}
	}

	private void ConfigureRibbonButtons(RibbonConfigurationType configType)
	{
		if (ribbonCommandsForSSSvc == null)
		{
			throw new ArgumentException("ribbonCommandsForSSSvc");
		}
		switch (configType)
		{
		case RibbonConfigurationType.DisableAll:
			ribbonCommandsForSSSvc["SSSvcAdminTab"] = true;
			ribbonCommandsForSSSvc["SSSvcManageApplications"] = false;
			ribbonCommandsForSSSvc["SSSvcNewApplication"] = false;
			ribbonCommandsForSSSvc["SSSvcDeleteApplication"] = false;
			ribbonCommandsForSSSvc["SSSvcEditApplication"] = false;
			ribbonCommandsForSSSvc["SSSvcManageKey"] = false;
			ribbonCommandsForSSSvc["SSSvcChangeKey"] = false;
			ribbonCommandsForSSSvc["SSSvcRefreshKey"] = false;
			ribbonCommandsForSSSvc["SSSvcManageCredentials"] = false;
			ribbonCommandsForSSSvc["SSSvcSetCredentials"] = false;
			ribbonCommandsForSSSvc["SSSvcManagePermissions"] = false;
			ribbonCommandsForSSSvc["SSSvcSetPermissions"] = false;
			break;
		case RibbonConfigurationType.HasItem:
			ribbonCommandsForSSSvc["SSSvcAdminTab"] = true;
			ribbonCommandsForSSSvc["SSSvcManageApplications"] = true;
			ribbonCommandsForSSSvc["SSSvcNewApplication"] = true;
			ribbonCommandsForSSSvc["SSSvcDeleteApplication"] = true;
			ribbonCommandsForSSSvc["SSSvcEditApplication"] = true;
			ribbonCommandsForSSSvc["SSSvcManageKey"] = false;
			ribbonCommandsForSSSvc["SSSvcChangeKey"] = false;
			ribbonCommandsForSSSvc["SSSvcRefreshKey"] = false;
			ribbonCommandsForSSSvc["SSSvcManageCredentials"] = true;
			ribbonCommandsForSSSvc["SSSvcSetCredentials"] = true;
			ribbonCommandsForSSSvc["SSSvcManagePermissions"] = true;
			ribbonCommandsForSSSvc["SSSvcSetPermissions"] = false;
			break;
		case RibbonConfigurationType.HasNoItem:
			ribbonCommandsForSSSvc["SSSvcAdminTab"] = true;
			ribbonCommandsForSSSvc["SSSvcManageApplications"] = true;
			ribbonCommandsForSSSvc["SSSvcNewApplication"] = true;
			ribbonCommandsForSSSvc["SSSvcDeleteApplication"] = false;
			ribbonCommandsForSSSvc["SSSvcEditApplication"] = false;
			ribbonCommandsForSSSvc["SSSvcManageKey"] = false;
			ribbonCommandsForSSSvc["SSSvcChangeKey"] = false;
			ribbonCommandsForSSSvc["SSSvcRefreshKey"] = false;
			ribbonCommandsForSSSvc["SSSvcManageCredentials"] = false;
			ribbonCommandsForSSSvc["SSSvcSetCredentials"] = false;
			ribbonCommandsForSSSvc["SSSvcManagePermissions"] = false;
			ribbonCommandsForSSSvc["SSSvcSetPermissions"] = false;
			break;
		case RibbonConfigurationType.NeedToGenerateOrRefreshKey:
			ribbonCommandsForSSSvc["SSSvcAdminTab"] = true;
			ribbonCommandsForSSSvc["SSSvcManageApplications"] = false;
			ribbonCommandsForSSSvc["SSSvcNewApplication"] = false;
			ribbonCommandsForSSSvc["SSSvcDeleteApplication"] = false;
			ribbonCommandsForSSSvc["SSSvcEditApplication"] = false;
			ribbonCommandsForSSSvc["SSSvcManageKey"] = false;
			ribbonCommandsForSSSvc["SSSvcChangeKey"] = false;
			ribbonCommandsForSSSvc["SSSvcRefreshKey"] = false;
			ribbonCommandsForSSSvc["SSSvcManageCredentials"] = false;
			ribbonCommandsForSSSvc["SSSvcSetCredentials"] = false;
			ribbonCommandsForSSSvc["SSSvcManagePermissions"] = false;
			ribbonCommandsForSSSvc["SSSvcSetPermissions"] = false;
			break;
		}
	}

	public void RaisePostBackEvent(string appIds)
	{
		if (!SPUtility.ValidateFormDigest())
		{
			return;
		}
		if (string.IsNullOrEmpty(appIds))
		{
			throw new ArgumentNullException("appIds");
		}
		try
		{
			using SPLongOperation sPLongOperation = new SPLongOperation(this);
			sPLongOperation.Begin();
			if (TargetApplicationsSection.DeleteTargetApplications(appIds, out var errorMessage))
			{
				sPLongOperation.End("TA_ManageSSSvcApplication.aspx");
				return;
			}
			throw new SPException(errorMessage);
		}
		catch (CommunicationException)
		{
			throw new SPException(Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding"));
		}
	}

	public ManageSSSvcApplication()
	{
	}
}
