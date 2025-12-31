using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Administration;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class DeploySettingsPage : ContentDeploymentPageBase
{
	protected RadioButton acceptJobSetRadioButton;

	protected RadioButton rejectJobSetRadioButton;

	protected DropDownList importSettingsDropDown;

	protected DropDownList exportSettingsDropDown;

	protected RadioButton encryptSetRadioButton;

	protected RadioButton exposeSetRadioButton;

	protected TextBox tempFilePath;

	protected TextBox reportCount;

	protected RadioButton enableSourceStatusCheck;

	protected RadioButton disableSourceStatusCheck;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		ULS.SendTraceTag(862616164u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "DeploySettingsPage.OnInit", null);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!Page.IsPostBack)
		{
			LoadValues();
		}
	}

	protected void LoadValues()
	{
		ContentDeploymentConfiguration instance = ContentDeploymentConfiguration.GetInstance();
		LoadDeploySettings(instance);
	}

	protected void DeploySetOkButtonClick(object sender, EventArgs e)
	{
		ContentDeploymentConfiguration instance = ContentDeploymentConfiguration.GetInstance();
		SubmitValues(instance);
		RedirectOnOK();
	}

	private void LoadDeploySettings(ContentDeploymentConfiguration settings)
	{
		if (settings.AcceptIncomingJobs)
		{
			acceptJobSetRadioButton.Checked = true;
		}
		else
		{
			rejectJobSetRadioButton.Checked = true;
		}
		PopulateServerDropDowns();
		importSettingsDropDown.SelectedValue = settings.ImportWebServer;
		exportSettingsDropDown.SelectedValue = settings.ExportWebServer;
		if (settings.RequiresSecureConnection)
		{
			encryptSetRadioButton.Checked = true;
		}
		else
		{
			exposeSetRadioButton.Checked = true;
		}
		tempFilePath.Text = settings.TemporaryFolder;
		reportCount.Text = settings.DefaultReportsPerJob.ToString(CultureInfo.InvariantCulture);
		if (settings.EnableSourceStatusCheck)
		{
			enableSourceStatusCheck.Checked = true;
		}
		else
		{
			disableSourceStatusCheck.Checked = true;
		}
	}

	private void SubmitValues(ContentDeploymentConfiguration settings)
	{
		if (acceptJobSetRadioButton.Checked)
		{
			settings.AcceptIncomingJobs = true;
		}
		else
		{
			settings.AcceptIncomingJobs = false;
		}
		settings.ImportWebServer = importSettingsDropDown.SelectedValue;
		settings.ExportWebServer = exportSettingsDropDown.SelectedValue;
		if (encryptSetRadioButton.Checked)
		{
			settings.RequiresSecureConnection = true;
		}
		else
		{
			settings.RequiresSecureConnection = false;
		}
		settings.TemporaryFolder = tempFilePath.Text.Trim();
		settings.DefaultReportsPerJob = Convert.ToUInt32(reportCount.Text.Trim(), CultureInfo.InvariantCulture);
		if (enableSourceStatusCheck.Checked)
		{
			settings.EnableSourceStatusCheck = true;
		}
		else
		{
			settings.EnableSourceStatusCheck = false;
		}
		settings.Update();
	}

	private void PopulateServerDropDowns()
	{
		if (SPFarm.Local.TimerService == null)
		{
			return;
		}
		foreach (SPServiceInstance instance in SPFarm.Local.TimerService.Instances)
		{
			if (instance != null && instance.Server != null && instance.Status == SPObjectStatus.Online && !string.IsNullOrEmpty(instance.Server.Name) && IsRunningAdminWebApp(instance.Server))
			{
				importSettingsDropDown.Items.Add(instance.Server.Name);
				exportSettingsDropDown.Items.Add(instance.Server.Name);
			}
		}
	}

	private static bool IsRunningAdminWebApp(SPServer server)
	{
		bool result = false;
		if (server != null)
		{
			Guid id = SPWebService.AdministrationService.Id;
			SPServiceInstance sPServiceInstance = null;
			foreach (SPServiceInstance serviceInstance in server.ServiceInstances)
			{
				if (serviceInstance.Service != null && serviceInstance.Service.Id == id)
				{
					sPServiceInstance = serviceInstance;
					break;
				}
			}
			result = sPServiceInstance != null && sPServiceInstance.Status == SPObjectStatus.Online;
		}
		return result;
	}
}
