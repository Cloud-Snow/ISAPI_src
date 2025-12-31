using System;
using System.Globalization;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Internal.UI;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.UserProfiles.Hybrid;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.UI;

public class CloudConfiguration : GlobalAdminPageBase
{
	private enum HybridFeature
	{
		FeatureFull,
		FeatureOneDrive,
		FeatureNone
	}

	private SPServiceContext serviceContext;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy;

	private HybridSettingsManager settingsManager;

	private SPO365LinkSettings hybridPersonalSiteLinkConfiguration;

	protected Literal CloudConfig_PageTitle;

	protected Literal CloudConfig_PageTitleInTitleArea;

	protected Literal CloudConfig_PageDesc_Desc;

	protected Literal CloudConfig_HybridPicker_Desc;

	protected Literal CloudConfig_HybridPicker_Desc2;

	protected InputFormSection CloudConfig_Section_Redirect;

	protected Literal CloudConfig_Redirect_Desc2;

	protected InputFormTextBox CloudConfig_Redirect_TextBox;

	protected InputFormCustomValidator CloudConfig_Redirect_TextBox_Validator;

	protected Literal CloudConfig_Audience_Desc;

	protected RadioButton CloudConfig_Audience_Everyone;

	protected RadioButton CloudConfig_Audience_Specific;

	protected RadioButton CloudConfig_HybridFeature_Full;

	protected RadioButton CloudConfig_HybridFeature_BusinessOnly;

	protected RadioButton CloudConfig_HybridFeature_None;

	protected AudienceEditor CloudConfig_Audience_Editor;

	protected Literal CloudConfig_HybridFeature_None_Desc;

	protected Literal CloudConfig_HybridFeature_Business_Desc;

	protected Literal CloudConfig_HybridFeature_Full_Desc;

	protected Literal CloudConfig_Section_HybridAdditionalFeature_Desc;

	private HybridFeature hybridFeature;

	protected override void OnInit(EventArgs e)
	{
		if (ServerApplication.IsSPO)
		{
			base.Response.StatusCode = 404;
			base.Response.Clear();
			base.Response.End();
			return;
		}
		serviceContext = SPServiceContext.Current;
		upaProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext);
		if (upaProxy == null)
		{
			ULS.SendTraceTag(7153225u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "CloudConfiguration: UserProfileApplicationProxy is null. Aborting.");
			throw new UserProfileApplicationNotAvailableException(StringResourceManager.GetString(LocStringId.Exception_UserProfileGlobal_ApplicationNotAvailable));
		}
		settingsManager = new HybridSettingsManager(serviceContext);
		hybridPersonalSiteLinkConfiguration = settingsManager.PersonalSiteLinkConfiguration;
		InitializeText();
	}

	private void InitializeControls()
	{
		CloudConfig_Redirect_TextBox.Text = hybridPersonalSiteLinkConfiguration.MySiteHostUrl;
		CloudConfig_Audience_Editor.Text = hybridPersonalSiteLinkConfiguration.AudienceText;
		CloudConfig_Audience_Everyone.Checked = hybridPersonalSiteLinkConfiguration.IsEnabledForEveryone;
		CloudConfig_Audience_Specific.Checked = !CloudConfig_Audience_Everyone.Checked;
		hybridFeature = HybridFeature.FeatureNone;
		if (!hybridPersonalSiteLinkConfiguration.HasEmptyMySiteHostUrl)
		{
			if (hybridPersonalSiteLinkConfiguration.RedirectSites)
			{
				hybridFeature = HybridFeature.FeatureFull;
			}
			else
			{
				hybridFeature = HybridFeature.FeatureOneDrive;
			}
		}
		switch (hybridFeature)
		{
		case HybridFeature.FeatureOneDrive:
			CloudConfig_HybridFeature_BusinessOnly.Checked = true;
			break;
		case HybridFeature.FeatureNone:
			CloudConfig_HybridFeature_None.Checked = true;
			break;
		default:
			CloudConfig_HybridFeature_Full.Checked = true;
			break;
		}
	}

	private void InitializeText()
	{
		Literal cloudConfig_PageTitle = CloudConfig_PageTitle;
		string text = (CloudConfig_PageTitleInTitleArea.Text = LoadString("CloudConfiguration_PageTitle"));
		cloudConfig_PageTitle.Text = text;
		CloudConfig_PageDesc_Desc.Text = LoadString("CloudConfiguration_PageDescription");
		CloudConfig_HybridPicker_Desc.Text = string.Format(CultureInfo.CurrentUICulture, OSAResourceManager.GetString("CloudConfiguration_HybridPicker_Description"), new object[2]
		{
			CreateLink("http://go.microsoft.com/fwlink/?LinkID=691611"),
			"</a>"
		});
		CloudConfig_HybridPicker_Desc2.Text = LoadString("CloudConfiguration_HybridPicker_Description2");
		CloudConfig_Redirect_Desc2.Text = LoadString("CloudConfiguration_Prerequisite_Desc2");
		string additionalNodes = "/Audience_Edit.aspx?ApplicationID=" + Uri.EscapeDataString(upaProxy.UserProfileApplication.Id.ToString());
		additionalNodes = SPUrlUtility.CombineUrl("/", SPUrlUtility.CombineUrl(SPUtility.RELATIVE_LAYOUTS_LATESTVERSION, additionalNodes));
		CloudConfig_Audience_Desc.Text = string.Format(CultureInfo.CurrentUICulture, OSAResourceManager.GetString("CloudConfiguration_Audience_Description"), new object[2]
		{
			CreateLink(additionalNodes),
			"</a>"
		});
		CloudConfig_HybridFeature_None_Desc.Text = LoadString("CloudConfig_HybridFeature_None_Desc");
		CloudConfig_HybridFeature_Business_Desc.Text = string.Format(CultureInfo.CurrentUICulture, OSAResourceManager.GetString("CloudConfig_HybridFeature_Business_Desc"), new object[2]
		{
			CreateLink("http://go.microsoft.com/fwlink/?LinkID=616103"),
			"</a>"
		});
		CloudConfig_HybridFeature_Full_Desc.Text = string.Format(CultureInfo.CurrentUICulture, OSAResourceManager.GetString("CloudConfig_HybridFeature_Full_Desc"), new object[2]
		{
			CreateLink("http://go.microsoft.com/fwlink/?LinkID=616102"),
			"</a>"
		});
		CloudConfig_Section_HybridAdditionalFeature_Desc.Text = string.Format(CultureInfo.CurrentUICulture, OSAResourceManager.GetString("CloudConfig_Section_HybridAdditionalFeature_Desc"), new object[2]
		{
			CreateLink("http://go.microsoft.com/fwlink/?LinkID=613711"),
			"</a>"
		});
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!base.IsPostBack)
		{
			InitializeControls();
		}
	}

	protected void CloudConfig_ButtonSection_OkBtn_Click(object sender, EventArgs e)
	{
		Validate();
		if (base.IsValid)
		{
			string text = CloudConfig_Redirect_TextBox.Text.Trim();
			string text2 = CloudConfig_Audience_Editor.Text.Trim();
			if (CloudConfig_HybridFeature_BusinessOnly.Checked)
			{
				hybridFeature = HybridFeature.FeatureOneDrive;
			}
			else if (CloudConfig_HybridFeature_Full.Checked)
			{
				hybridFeature = HybridFeature.FeatureFull;
			}
			else
			{
				hybridFeature = HybridFeature.FeatureNone;
			}
			if (HybridFeature.FeatureNone == hybridFeature)
			{
				text = null;
			}
			bool flag = HybridFeature.FeatureFull == hybridFeature;
			bool flag2 = CloudConfig_Audience_Everyone.Checked;
			ULS.SendTraceTag(7153226u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "CloudConfiguration.aspx: new hybrid remote setting initiated. Location={0} Target={1} Sites={2}", text, text2, flag);
			hybridPersonalSiteLinkConfiguration.MySiteHostUrl = text;
			hybridPersonalSiteLinkConfiguration.AudienceText = (flag2 ? string.Empty : text2);
			hybridPersonalSiteLinkConfiguration.RedirectSites = flag;
			hybridPersonalSiteLinkConfiguration.Save();
			ULS.SendTraceTag(7153227u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "CloudConfiguration.aspx: new hybrid remote setting updated successfully.");
			RedirectOnOK();
		}
	}

	protected virtual void ValidateRedirectUrl(object sender, ServerValidateEventArgs e)
	{
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		string text = e.Value.Trim();
		if (string.IsNullOrEmpty(text))
		{
			return;
		}
		try
		{
			new Uri(text);
			if (text.Length > hybridPersonalSiteLinkConfiguration.MySiteHostUrlMaxLength)
			{
				throw new UriFormatException();
			}
		}
		catch (UriFormatException ex)
		{
			e.IsValid = false;
			CloudConfig_Redirect_TextBox_Validator.ErrorMessage = ex.Message;
		}
	}

	private static string CreateLink(string url)
	{
		return string.Format(CultureInfo.InvariantCulture, "<a target=\"_blank\" href=\"{0}\">", new object[1] { url });
	}

	private static string LoadString(string res)
	{
		return SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentUICulture, OSAResourceManager.GetString(res)));
	}
}
