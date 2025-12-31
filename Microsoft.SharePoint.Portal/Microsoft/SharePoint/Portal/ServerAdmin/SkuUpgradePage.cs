using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Threading;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.UI;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.ServerAdmin;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SkuUpgradePage : GlobalAdminPageBase
{
	private const int CheckJobPeriod = 20000;

	private const int MaxJobTries = 15;

	private const string SuccessRedirectPage = "/_admin/success.aspx?text=EnablePremiumFeaturesSuccessText&Source=EnableFeatures.aspx";

	private const string FailureRedirectPage = "/_admin/failure.aspx?text=EnablePremiumFeaturesFailureText";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected RadioButton RadioBtnStandardFeatures;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected RadioButton RadioBtnPremiumFeatures;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Button BtnSaveTop;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Button BtnSaveBottom;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected TextBox TextBoxPidKey;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.WebControls.InputFormSection FormSectionPidKey;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageHeadTags PageHeader;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Literal EncodedLiteral3;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected CustomValidator PidKeyValidator;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected RequiredFieldValidator PidKeyRequiredValidator;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected void ValidatePidKey(object sender, ServerValidateEventArgs e)
	{
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		bool flag = false;
		string empty = string.Empty;
		string text = TextBoxPidKey.Text.Trim();
		text = text.Replace("-", string.Empty);
		if (text.Length == 25)
		{
			flag = (string.IsNullOrEmpty(empty = CheckForValidOfficeServerPremiumPidKey(text)) ? true : false);
		}
		else
		{
			flag = false;
			empty = StringResourceManager.GetString(LocStringId.SkuUpgrade_InvalidProductKey);
		}
		e.IsValid = flag;
		PidKeyValidator.ErrorMessage = SPHttpUtility.NoEncode(empty);
	}

	private static string CheckForValidOfficeServerPremiumPidKey(string pidKey)
	{
		SetupLicensingError setupLicensingError = SetupLicensingError.Unknown;
		string errorMessageFromErrorCode = SetupLicensing.GetErrorMessageFromErrorCode(setupLicensingError);
		string text = null;
		try
		{
			text = Path.Combine(SetupUtility.InstallLocationBinPath, "pkeyconfig-office.xrm-ms");
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(926508595u, ULSCat.msoulscat_OSRV_SetupUpgrade, ex, "Unable to get the path to the office server dpc file.");
			return errorMessageFromErrorCode;
		}
		PidKey pidKey2 = SetupLicensing.ValidatePidKey(pidKey, "82503<````=````=````=````=`````>@@@@@", text);
		if (pidKey2 != null && pidKey2.IsValid)
		{
			Guid guid = IdentifyConvertibleProduct();
			setupLicensingError = ((!(pidKey2.Acid == guid)) ? SetupLicensingError.OutOfRangePidKey : SetupLicensingError.Success);
		}
		errorMessageFromErrorCode = SetupLicensing.GetErrorMessageFromErrorCode(setupLicensingError);
		if (SetupLicensingError.OutOfRangePidKey == setupLicensingError)
		{
			errorMessageFromErrorCode = string.Format(CultureInfo.CurrentCulture, errorMessageFromErrorCode, new object[2]
			{
				StringResourceManager.GetString(LocStringId.SkuUpgrade_OfficeServerStandard),
				StringResourceManager.GetString(LocStringId.SkuUpgrade_OfficeServerPremium)
			});
		}
		return errorMessageFromErrorCode;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SkuUpgradePage()
	{
	}

	private static Guid IdentifyInstalledProduct()
	{
		if (SetupLicensing.IsProductInstalled(SetupLicensingConstants.Acid.OfficeServerStandardTrial))
		{
			return SetupLicensingConstants.Acid.OfficeServerStandardTrial;
		}
		if (SetupLicensing.IsProductInstalled(SetupLicensingConstants.Acid.OfficeServerStandard))
		{
			return SetupLicensingConstants.Acid.OfficeServerStandard;
		}
		if (SetupLicensing.IsProductInstalled(SetupLicensingConstants.Acid.OfficeServerFisStandardTrial))
		{
			return SetupLicensingConstants.Acid.OfficeServerFisStandardTrial;
		}
		if (SetupLicensing.IsProductInstalled(SetupLicensingConstants.Acid.OfficeServerFisStandard))
		{
			return SetupLicensingConstants.Acid.OfficeServerFisStandard;
		}
		return SetupLicensingConstants.Acid.OfficeServerPremium;
	}

	private static Guid IdentifyConvertibleProduct()
	{
		Guid result = Guid.Empty;
		if (SetupLicensing.IsProductInstalled(SetupLicensingConstants.Acid.OfficeServerStandardTrial))
		{
			result = SetupLicensingConstants.Acid.OfficeServerPremiumTrial;
		}
		else if (SetupLicensing.IsProductInstalled(SetupLicensingConstants.Acid.OfficeServerStandard))
		{
			result = SetupLicensingConstants.Acid.OfficeServerPremium;
		}
		return result;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		if (!Page.IsPostBack)
		{
			if (SetupLicensing.IsProductInstalled(SetupLicensingConstants.Acid.OfficeServerStandardTrial, SetupLicensingConstants.Acid.OfficeServerStandard))
			{
				RadioBtnStandardFeatures.Checked = true;
				BtnSaveTop.Enabled = false;
				BtnSaveBottom.Enabled = false;
			}
			else if (SetupLicensing.IsProductInstalled(SetupLicensingConstants.Acid.OfficeServerFisStandardTrial, SetupLicensingConstants.Acid.OfficeServerFisStandard))
			{
				RadioBtnStandardFeatures.Enabled = false;
				RadioBtnPremiumFeatures.Enabled = false;
				RadioBtnStandardFeatures.Checked = true;
				BtnSaveTop.Enabled = false;
				BtnSaveBottom.Enabled = false;
				FormSectionPidKey.Visible = false;
			}
			else
			{
				RadioBtnStandardFeatures.Enabled = false;
				RadioBtnPremiumFeatures.Enabled = false;
				RadioBtnPremiumFeatures.Checked = true;
				BtnSaveTop.Enabled = false;
				BtnSaveBottom.Enabled = false;
				FormSectionPidKey.Visible = false;
			}
			string format = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.SkuUpgrade_SelectFeatureSetDescriptionLiteral3));
			EncodedLiteral3.Text = SPHttpUtility.NoEncode(string.Format(CultureInfo.CurrentCulture, format, new object[2] { "<a href=javascript:HelpWindowKey(\"PremiumFeatures\")>", "</a>" }));
		}
		else if (RadioBtnStandardFeatures.Checked)
		{
			BtnSaveTop.Enabled = false;
			BtnSaveBottom.Enabled = false;
		}
		else
		{
			BtnSaveTop.Enabled = true;
			BtnSaveBottom.Enabled = true;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="sender"></param>
	/// <param name="args"></param>
	protected void BtnSave_Click(object sender, EventArgs args)
	{
		Validate();
		if (!base.IsValid)
		{
			return;
		}
		SPService value = SPFarm.Local.Services.GetValue<PortalService>(string.Empty);
		if (null == value)
		{
			PageLevelError1.ErrorText = StringResourceManager.GetString(LocStringId.SkuUpgrade_PortalServiceNotFound);
			return;
		}
		SkuUpgradeJob value2 = value.JobDefinitions.GetValue<SkuUpgradeJob>("SkuUpgradeJob");
		if (null != value2)
		{
			string valueToEncode = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.SkuUpgrade_RunningSkuUpgradeJob), new object[1] { value2.DisplayName });
			PageLevelError1.ErrorText = SPHttpUtility.HtmlEncode(valueToEncode);
			return;
		}
		string strRedirectPage = "/_admin/failure.aspx?text=EnablePremiumFeaturesFailureText";
		SPLongOperation sPLongOperation = new SPLongOperation(this);
		sPLongOperation.Begin();
		try
		{
			value2 = new SkuUpgradeJob("SkuUpgradeJob", value);
			value2.Schedule = new SPOneTimeSchedule(DateTime.Now);
			value2.FromProduct = IdentifyInstalledProduct();
			value2.ToProduct = IdentifyConvertibleProduct();
			value2.Update();
			Guid id = value2.Id;
			int num = 0;
			bool flag = false;
			SPJobDefinition sPJobDefinition = null;
			do
			{
				Thread.Sleep(20000);
				sPJobDefinition = SPFarm.Local.GetObject(id) as SPJobDefinition;
				if (null == sPJobDefinition)
				{
					foreach (SPJobHistory historyEntry in value2.HistoryEntries)
					{
						if (historyEntry.Status == SPRunningJobStatus.Failed)
						{
							flag = true;
						}
					}
				}
				num = checked(num + 1);
			}
			while (null != sPJobDefinition && num < 15);
			if (!flag && num < 15)
			{
				SetupLicensing.ConvertLicenseStateInFarm(value2.FromProduct, value2.ToProduct, overwrite: true);
				strRedirectPage = "/_admin/success.aspx?text=EnablePremiumFeaturesSuccessText&Source=EnableFeatures.aspx";
			}
		}
		finally
		{
			sPLongOperation.End(strRedirectPage);
		}
	}
}
