using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AnalysisServicesKpiNewFormControl : KpiFormControlBase
{
	protected Microsoft.SharePoint.WebControls.InputFormTextBox TextBoxName;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox TextBoxComments;

	protected AssetUrlSelector DataConnectionPicker;

	protected KpiDetailsLinkControl DetailsLinkControl;

	protected InputFormASKPIPicking KpiPicker;

	protected InputFormKPIUpdateRules KpiUpdateRules;

	protected Label ODCWarningText;

	protected Microsoft.SharePoint.WebControls.InputFormCustomValidator DataConnectionValidator;

	private KPIConsts.ODCData odcInfo;

	protected override void OnLoad(EventArgs e)
	{
		DataConnectionPicker.AssetUrlChanged += DataConnectionPicker_UrlChanged;
		if (!Page.IsPostBack)
		{
			SetLimits();
		}
		base.OnLoad(e);
	}

	protected override void OnPreRender(EventArgs e)
	{
		EnsureChildControls();
		string dclUrl = GetDclUrl();
		if (!string.IsNullOrEmpty(dclUrl))
		{
			DataConnectionPicker.DefaultOpenLocationUrl = dclUrl;
			DataConnectionPicker.DefaultToLastUsedLocation = false;
		}
		if (!string.IsNullOrEmpty(DataConnectionPicker.AssetUrl) && odcInfo == null)
		{
			if (ViewState["odcInfo"] != null)
			{
				odcInfo = (KPIConsts.ODCData)ViewState["odcInfo"];
			}
			else
			{
				GetOdcInfo(DataConnectionPicker.AssetUrl);
			}
		}
		if (odcInfo != null && !string.IsNullOrEmpty(odcInfo.ConnectionString) && !string.IsNullOrEmpty(odcInfo.Cube))
		{
			KpiPicker.ConnectionInfo = odcInfo;
			if (!odcInfo.ConnectionString.ToUpperInvariant().Contains("use encryption for data=true".ToUpperInvariant()))
			{
				ODCWarningText.CssClass = "required";
				ODCWarningText.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_DataNotEncrypt_Warning_Text));
			}
		}
		else
		{
			ODCWarningText.Text = SPHttpUtility.NoEncode(string.Empty);
		}
		base.OnPreRender(e);
	}

	protected override bool ApplyChanges()
	{
		SPListItem sPListItem = base.ParentList.AddItem();
		sPListItem["ContentTypeId"] = new SPContentTypeId("0x00A7470EADF4194e2e9ED1031B61DA088404");
		return UpdateKPI(sPListItem);
	}

	protected bool UpdateKPI(SPListItem kpiItem)
	{
		if (kpiItem == null)
		{
			throw new ArgumentNullException("kpiItem");
		}
		kpiItem["Title"] = TextBoxName.Text;
		kpiItem[new Guid("0121CB2B-4515-44f2-9D5A-0DCB3BF556AA")] = TextBoxComments.Text;
		kpiItem[new Guid("A9EA6E2D-BC5C-4ccc-BAD8-8DDFE519710F")] = DataConnectionPicker.AssetUrl;
		kpiItem[new Guid("DD83A5ED-83C5-47b7-823A-415C6EA1B8A3")] = KpiPicker.DisplayFolder;
		kpiItem[new Guid("291AACDA-4CFB-4d59-968B-5E2EA0C9EAB7")] = KpiPicker.KpiName;
		string value = ((!string.IsNullOrEmpty(DetailsLinkControl.DetailsLinkUrl)) ? KPIHelper.CreateWSSUrlProperty(DetailsLinkControl.DetailsLinkUrl) : null);
		kpiItem[new Guid("9730102C-9470-4515-960E-6DFB2D89A68B")] = value;
		kpiItem[new Guid("F6DF49EC-807B-4d40-A7DA-A17684121F92")] = KpiPicker.IncludeChildIndicators;
		if (KpiUpdateRules.UpdateChoice == "UpdateRulesStoreValue")
		{
			try
			{
				if (KpiPicker.KpiData.Name == null)
				{
					if (ViewState["odcInfo"] != null)
					{
						odcInfo = (KPIConsts.ODCData)ViewState["odcInfo"];
					}
					else
					{
						GetOdcInfo(DataConnectionPicker.AssetUrl);
					}
					KpiPicker.KpiData = KPIHelper.getASKPI(odcInfo, KpiPicker.KpiName);
				}
				kpiItem[new Guid("249A1C1A-5A3E-4173-ABAD-779B01892510")] = KpiPicker.KpiData.Description;
				if (double.TryParse(KpiPicker.KpiData.Goal, NumberStyles.Currency, CultureInfo.CurrentCulture, out var result))
				{
					kpiItem[new Guid("6E4B3AAD-350D-42fa-BD61-D1DE715B45DB")] = result.ToString(CultureInfo.InvariantCulture);
				}
				kpiItem[new Guid("E9DF93F4-7951-474b-8CC4-E240C2F5E600")] = KpiPicker.KpiData.Goal;
				if (double.TryParse(KpiPicker.KpiData.AsKpiValue, NumberStyles.Currency, CultureInfo.CurrentCulture, out result))
				{
					kpiItem[new Guid("F0816223-FD98-41f9-AA57-B7F7DB462FAA")] = result.ToString(CultureInfo.InvariantCulture);
				}
				kpiItem[new Guid("3366AAE9-30A9-43f5-A2CB-1A6EE44E2CE4")] = KpiPicker.KpiData.AsKpiValue;
				if (double.TryParse(KpiPicker.KpiData.Status, NumberStyles.Currency, CultureInfo.CurrentCulture, out result))
				{
					kpiItem[new Guid("3C497036-038F-41db-AEC7-C9849649B135")] = result.ToString(CultureInfo.InvariantCulture);
				}
				if (double.TryParse(KpiPicker.KpiData.Trend, NumberStyles.Currency, CultureInfo.CurrentCulture, out result))
				{
					kpiItem[new Guid("11A86235-9D18-4134-B58C-FA7243F4CBBA")] = result.ToString(CultureInfo.InvariantCulture);
				}
				kpiItem[new Guid("96226EED-EC6F-4f0e-ADD5-9CFE66A441A0")] = false;
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(930116150u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception thrown trying to create new SharePoint List Indicator {0}. Exception: {1} ", TextBoxName.Text, ex.ToString());
				return false;
			}
		}
		else
		{
			kpiItem[new Guid("96226EED-EC6F-4f0e-ADD5-9CFE66A441A0")] = true;
		}
		kpiItem.Update();
		return true;
	}

	protected void DataConnectionPicker_UrlChanged(object sender, EventArgs e)
	{
		if (!string.IsNullOrEmpty(DataConnectionPicker.AssetUrl))
		{
			try
			{
				GetOdcInfo(DataConnectionPicker.AssetUrl);
				return;
			}
			catch (ArgumentException ex)
			{
				DataConnectionValidator.IsValid = false;
				DataConnectionValidator.ErrorMessage = ex.Message;
				KpiPicker.ConnectionInfo = null;
				return;
			}
		}
		KpiPicker.ConnectionInfo = null;
	}

	protected void ValidateODC(object source, ServerValidateEventArgs args)
	{
		if (source == null)
		{
			throw new ArgumentNullException("source");
		}
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		Microsoft.SharePoint.WebControls.InputFormCustomValidator inputFormCustomValidator = (Microsoft.SharePoint.WebControls.InputFormCustomValidator)source;
		try
		{
			if (string.IsNullOrEmpty(DataConnectionPicker.AssetUrl))
			{
				args.IsValid = false;
				inputFormCustomValidator.ErrorMessage = StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_MustSpecifyODC_Error_Text);
				DataConnectionPicker.Focus();
			}
			else
			{
				GetOdcInfo(DataConnectionPicker.AssetUrl);
				args.IsValid = true;
			}
		}
		catch (ArgumentException ex)
		{
			args.IsValid = false;
			inputFormCustomValidator.ErrorMessage = ex.Message;
			DataConnectionPicker.Focus();
		}
	}

	protected void GetOdcInfo(string filename)
	{
		try
		{
			odcInfo = KPIHelper.GetODCData(filename);
			ViewState.Add("odcInfo", odcInfo);
		}
		catch (ArgumentException)
		{
			DataConnectionValidator.ErrorMessage = StringResourceManager.GetString(LocStringId.SiteAdminCreateASKPI_ODCNotExist_Error_Text);
			DataConnectionValidator.IsValid = false;
			KpiPicker.ConnectionInfo = null;
			ViewState["odcInfo"] = null;
		}
	}

	private void SetLimits()
	{
		TextBoxName.MaxLength = 255;
		TextBoxComments.MaxLength = 2048;
		DataConnectionPicker.Focus();
	}

	private string GetDclUrl()
	{
		string text = null;
		if (ViewState["DclUrl"] != null)
		{
			text = ViewState["DclUrl"] as string;
		}
		else
		{
			text = DashboardHelper.FindDataConnectionLibrary();
			ViewState["DclUrl"] = text;
		}
		return text;
	}
}
