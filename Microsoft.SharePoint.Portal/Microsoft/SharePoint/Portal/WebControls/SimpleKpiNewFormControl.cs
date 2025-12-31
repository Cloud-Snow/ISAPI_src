using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SimpleKpiNewFormControl : KpiFormControlBase
{
	protected Microsoft.SharePoint.WebControls.InputFormTextBox TextBoxName;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox TextBoxDescription;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox TextBoxComments;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox TextBoxValue;

	protected KpiDetailsLinkControl DetailsLinkControl;

	protected InputFormKPIStatusRule KPIStatusRule;

	protected Microsoft.SharePoint.WebControls.InputFormRequiredFieldValidator TextBoxNameValidator;

	protected Microsoft.SharePoint.WebControls.InputFormRequiredFieldValidator IndicatorValueRequireValidator;

	protected override void OnLoad(EventArgs e)
	{
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		TextBoxName.Focus();
		if (!Page.IsPostBack)
		{
			SetLimits();
		}
		base.OnLoad(e);
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		if (!TextBoxNameValidator.IsValid)
		{
			TextBoxName.Focus();
		}
		else if (!IndicatorValueRequireValidator.IsValid)
		{
			TextBoxValue.Focus();
		}
		base.OnPreRender(e);
	}

	protected override bool ApplyChanges()
	{
		try
		{
			SPListItem sPListItem = base.ParentList.AddItem();
			sPListItem["ContentTypeId"] = new SPContentTypeId("0x00A7470EADF4194e2e9ED1031B61DA088401");
			return UpdateKPI(sPListItem, base.ParentList);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(930116206u, ULSCat.msoulscat_SPS_BusinessData, ex, "Exception thrown trying to create new SharePoint List Indicator {0}.", TextBoxName.Text);
			throw;
		}
	}

	protected bool UpdateKPI(SPListItem kpiItem, SPList kpiList)
	{
		if (kpiItem == null)
		{
			throw new ArgumentNullException("kpiItem");
		}
		if (kpiList == null)
		{
			throw new ArgumentNullException("kpiList");
		}
		try
		{
			kpiItem["Title"] = TextBoxName.Text;
			kpiItem[new Guid("249A1C1A-5A3E-4173-ABAD-779B01892510")] = TextBoxDescription.Text;
			kpiItem[new Guid("6E4B3AAD-350D-42fa-BD61-D1DE715B45DB")] = KPIStatusRule.GoalValue;
			kpiItem[new Guid("E84A049E-230D-4751-8D5C-8F615E968DF2")] = KPIStatusRule.WarningValue;
			kpiItem[new Guid("56747800-D36E-4625-ABE3-B1BC74A7D5F8")] = KPIStatusRule.LowerValuesAreBetter;
			kpiItem[new Guid("F0816223-FD98-41f9-AA57-B7F7DB462FAA")] = double.Parse(TextBoxValue.Text, CultureInfo.CurrentCulture);
			if (!string.IsNullOrEmpty(TextBoxComments.Text))
			{
				kpiItem[new Guid("0121CB2B-4515-44f2-9D5A-0DCB3BF556AA")] = TextBoxComments.Text;
			}
			string value = ((!string.IsNullOrEmpty(DetailsLinkControl.DetailsLinkUrl)) ? KPIHelper.CreateWSSUrlProperty(DetailsLinkControl.DetailsLinkUrl) : null);
			kpiItem[new Guid("9730102C-9470-4515-960E-6DFB2D89A68B")] = value;
			kpiItem[new Guid("96226EED-EC6F-4f0e-ADD5-9CFE66A441A0")] = true;
			kpiItem.Update();
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(930116207u, ULSCat.msoulscat_SPS_BusinessData, ex, "Exception thrown trying to create new Simple Indicator {0}.", TextBoxName.Text);
			throw;
		}
		return true;
	}

	protected void ValidateStatusRule(object source, ServerValidateEventArgs args)
	{
		if (source == null)
		{
			throw new ArgumentNullException("source");
		}
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = KPIStatusRule.IsValid;
		((Microsoft.SharePoint.WebControls.InputFormCustomValidator)source).ErrorMessage = KPIStatusRule.ErrorMessage;
	}

	protected void ValidateIndicatorValue(object source, ServerValidateEventArgs args)
	{
		if (source == null)
		{
			throw new ArgumentNullException("source");
		}
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		double result;
		if (string.IsNullOrEmpty(TextBoxValue.Text))
		{
			args.IsValid = true;
		}
		else if (!double.TryParse(TextBoxValue.Text, NumberStyles.Number, CultureInfo.CurrentCulture, out result))
		{
			args.IsValid = false;
			((Microsoft.SharePoint.WebControls.InputFormCustomValidator)source).ErrorMessage = StringResourceManager.GetString(LocStringId.SiteAdminCreateSimpleKPI_ValueNotNumber_Error_Text);
			TextBoxValue.Focus();
		}
		else
		{
			args.IsValid = true;
		}
	}

	private void SetLimits()
	{
		TextBoxName.MaxLength = 255;
		TextBoxDescription.MaxLength = 2048;
		TextBoxComments.MaxLength = 2048;
	}
}
