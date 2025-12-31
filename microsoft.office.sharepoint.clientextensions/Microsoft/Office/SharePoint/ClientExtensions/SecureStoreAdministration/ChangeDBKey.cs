using System;
using System.Globalization;
using System.ServiceModel;
using System.ServiceModel.Security;
using System.Threading;
using System.Web.UI.WebControls;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;

public class ChangeDBKey : SSSAdminBasePage
{
	protected PageLevelError pageLevelError;

	protected ButtonSection BtnSectionBottom;

	protected EncodedLiteral KeyManagementPageTitle;

	protected EncodedLiteral topLegend1;

	protected EncodedLiteral topLegend2;

	protected TextBox SSSvcPassPhrase;

	protected TextBox SSSvcConfirmPassPhrase;

	protected EncodedLiteral labelConfirmPassPhrase;

	protected RequiredFieldValidator SSSvcConfirmPassPhraseValidator;

	protected CustomValidator CusValPassPhraseComplexity;

	protected Button OkButton;

	public override string PageToRedirectOnCancel => string.Empty;

	protected KeyManagementMode PageMode
	{
		get
		{
			if (Page.Request["Mode"] == 1.ToString(CultureInfo.InvariantCulture))
			{
				return KeyManagementMode.RefreshKey;
			}
			return KeyManagementMode.GenerateNewKey;
		}
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SPScenarioContext context = SPScenarioContext.GetContext(this, CultureInfo.CurrentUICulture);
		if (context == null)
		{
			SSSAdminHelper.ScenarioIdErrorHandler(this, "OnLoad");
		}
		if (!Page.IsPostBack)
		{
			try
			{
				if (PageMode == KeyManagementMode.RefreshKey)
				{
					PreparePageForRefreshKey();
				}
				else if (base.CurrentProxy.IsMasterSecretKeyPopulated())
				{
					topLegend1.Text = SPHttpUtility.NoEncode(Resources.ResourceManager.GetString("SSSAdmin_GenerateNewKeyTopLegend", CultureInfo.CurrentUICulture));
				}
				Page.SetFocus(SSSvcPassPhrase);
				context.PersistDataToSessionState("AppId", base.ServiceAppId);
				context.PersistDataToSessionState("IsPopUI", SPContext.Current.IsPopUI);
				context.PersistDataToSessionState("Mode", PageMode);
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "Error occured while generating or refreshing key for secure store service application {0}. Error message: {1}", base.CurrentProxy.Name, ex.Message);
				OkButton.Enabled = false;
				pageLevelError.ErrorText = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding", CultureInfo.CurrentUICulture);
			}
			catch (CommunicationException ex2)
			{
				ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "Error occured while generating or refreshing key for secure store service application {0}. Error message: {1}", base.CurrentProxy.Name, ex2.Message);
				OkButton.Enabled = false;
				pageLevelError.ErrorText = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding", CultureInfo.CurrentUICulture);
			}
		}
		Page.Form.DefaultButton = OkButton.UniqueID;
		Page.Form.DefaultFocus = SSSvcPassPhrase.UniqueID;
	}

	protected void CusVal_PassPhraseComplexity(object sender, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (!(sender is CustomValidator customValidator))
		{
			args.IsValid = false;
			return;
		}
		try
		{
			SecureStoreServiceApplicationProxy.ValidateProposedPassphraseComplexity(SSSvcPassPhrase.Text);
		}
		catch (SecureStoreServiceException ex)
		{
			customValidator.ErrorMessage = ex.Message;
			args.IsValid = false;
		}
		catch (CommunicationException)
		{
			customValidator.ErrorMessage = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding");
			args.IsValid = false;
		}
	}

	protected void OkButton_Click(object sender, EventArgs e)
	{
		if (!Page.IsValid || !SPUtility.ValidateFormDigest())
		{
			return;
		}
		SPScenarioContext context = SPScenarioContext.GetContext(this, CultureInfo.CurrentUICulture);
		if (context != null)
		{
			bool flag = true;
			using SPLongOperation sPLongOperation = new SPLongOperation(this);
			sPLongOperation.Begin();
			try
			{
				string text = SSSvcPassPhrase.Text;
				if (PageMode == KeyManagementMode.GenerateNewKey)
				{
					bool flag2 = !base.CurrentProxy.IsMasterSecretKeyPopulated();
					string changeKeyToken = base.CurrentProxy.GetChangeKeyToken();
					base.CurrentProxy.ChangeKey(changeKeyToken, text);
					int num = 0;
					while (!base.CurrentProxy.IsMasterSecretKeyPopulated())
					{
						num++;
						if (num > 20)
						{
							throw new SPException(Resources.ResourceManager.GetString("SSSAdmin_NoMasterKeyPopulated", CultureInfo.CurrentUICulture));
						}
						Thread.Sleep(1000);
					}
					if (flag2)
					{
						base.CurrentProxy.SetChangeKeyPassphrase(text);
						base.CurrentProxy.SetKey(text);
					}
					else
					{
						base.CurrentProxy.SetChangeKeyPassphrase(text);
					}
				}
				else
				{
					base.CurrentProxy.SetChangeKeyPassphrase(text);
					base.CurrentProxy.SetKey(text);
				}
			}
			catch (FaultException ex)
			{
				flag = false;
				ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "Failed to generate/refresh key due to error:" + ex.Message);
			}
			catch (SecureStoreServiceException ex2)
			{
				flag = false;
				ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "Failed to generate/refresh key due to error:" + ex2.Message);
			}
			catch (SPException ex3)
			{
				flag = false;
				ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "Failed to generate/refresh key due to error:" + ex3.Message);
			}
			catch (SecurityNegotiationException)
			{
				flag = false;
				ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "The current user does not have the corresponding access right for secure store service application {0}.", new object[1] { base.ServiceAppId }));
				SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
			}
			catch (CommunicationException ex5)
			{
				flag = false;
				ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "Failed to generate/refresh key due to error:" + ex5.Message);
			}
			if (flag)
			{
				if (SPContext.Current.IsPopUI)
				{
					SSSAdminHelper.RegisterScriptToCloseDialog(Page);
				}
				else
				{
					sPLongOperation.End("ManageSSSvcApplication.aspx?AppId=" + base.ServiceAppId);
				}
			}
			else
			{
				string strRedirectPage = context.TransitionToNextPage(redirect: false);
				sPLongOperation.End(strRedirectPage);
			}
			return;
		}
		SSSAdminHelper.ScenarioIdErrorHandler(this, "BtnOK_OnClick");
	}

	private void PreparePageForRefreshKey()
	{
		if (!base.CurrentProxy.IsMasterSecretKeyPopulated())
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Master key was not populated while trying to refresh key.");
			throw new InvalidOperationException(Resources.ResourceManager.GetString("SSSAdmin_NoMasterKeyPopulated", CultureInfo.CurrentUICulture));
		}
		KeyManagementPageTitle.Text = SPHttpUtility.NoEncode(Resources.ResourceManager.GetString("SSSAdmin_RefreshKeyPageTitle", CultureInfo.CurrentUICulture));
		topLegend1.Visible = false;
		topLegend2.Text = SPHttpUtility.NoEncode(Resources.ResourceManager.GetString("SSSAdmin_RefreshKeyTopLegend2", CultureInfo.CurrentUICulture));
		labelConfirmPassPhrase.Visible = false;
		SSSvcConfirmPassPhrase.Visible = false;
		SSSvcConfirmPassPhraseValidator.Enabled = false;
		CusValPassPhraseComplexity.Enabled = false;
	}

	public ChangeDBKey()
	{
	}
}
