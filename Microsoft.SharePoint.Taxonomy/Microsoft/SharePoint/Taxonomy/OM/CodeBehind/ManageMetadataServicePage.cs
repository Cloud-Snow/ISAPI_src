using System;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.UI;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Taxonomy.Internal;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Taxonomy.OM.CodeBehind;

/// <summary>Reserved for internal use.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class ManageMetadataServicePage : GlobalAdminPageBase
{
	/// <summary>Reserved for internal use.</summary>
	protected TextBox nameTextBox;

	/// <summary>Reserved for internal use.</summary>
	protected ContentDatabaseSection databaseSection;

	/// <summary>Reserved for internal use.</summary>
	protected TextBox hubUrlTextBox;

	/// <summary>Reserved for internal use.</summary>
	protected CheckBox reportErrorCheckBox;

	/// <summary>Reserved for internal use.</summary>
	protected CheckBox associationCheckBox;

	/// <summary>Reserved for internal use.</summary>
	protected InputFormSection contentTypeSyncAndProxySection;

	/// <summary>Reserved for internal use.</summary>
	protected IisWebServiceApplicationPoolSection applicationPoolSection;

	protected EncodedLiteral hubUrlReadonlyLiteral;

	/// <summary>Reserved for internal use.</summary>
	protected DelegateValidationControl metadataAppValidation;

	/// <summary>Reserved for internal use.</summary>
	protected DelegateValidationControl nameValidation;

	protected override bool AccessibleByDelegatedAdminGroup => false;

	private Guid ApplicationId
	{
		get
		{
			Guid result = Guid.Empty;
			if (SPRequestParameterUtility.IsNotNull(base.Request))
			{
				try
				{
					result = SPRequestParameterUtility.GetValue<Guid>(base.Request, "appid");
				}
				catch (FormatException)
				{
					throw new SPException(Resources.GetString("ErrorInvalidApplicationIdQueryString"));
				}
			}
			return result;
		}
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		((DialogMaster)Page.Master).OkButton.Click += OkButton_Click;
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!Page.IsPostBack)
		{
			LoadValues();
			return;
		}
		metadataAppValidation.ValidationCallback = MetadataApplicationValidationCallback;
		nameValidation.ValidationCallback = NameValidationCallback;
	}

	/// <summary>Reserved for internal use.</summary>
	protected void LoadValues()
	{
		databaseSection.Description = "";
		databaseSection.FailoverServerDescription = "";
		Guid applicationId = ApplicationId;
		if (applicationId == Guid.Empty)
		{
			InitializeForCreate();
			return;
		}
		MetadataWebServiceApplication applicationById = MetadataWebServiceApplication.GetApplicationById(applicationId);
		if (applicationById != null)
		{
			InitializeForEdit(applicationById);
			return;
		}
		throw new SPException(Resources.GetString("ErrorInvalidApplicationIdQueryString"));
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected void OkButton_Click(object sender, EventArgs e)
	{
		SPUtility.ValidateFormDigest();
		if (!Page.IsValid)
		{
			return;
		}
		string text = string.Empty;
		if (hubUrlTextBox.Enabled && !string.IsNullOrEmpty(hubUrlTextBox.Text))
		{
			text = hubUrlTextBox.Text.Trim();
		}
		try
		{
			Guid applicationId = ApplicationId;
			SPIisWebServiceApplicationPool sPIisWebServiceApplicationPool = null;
			try
			{
				sPIisWebServiceApplicationPool = applicationPoolSection.GetOrCreateApplicationPool();
			}
			catch (SPDuplicateObjectException)
			{
				metadataAppValidation.IsValid = false;
				metadataAppValidation.ErrorMessage = Resources.GetString("ErrorDuplicateApplicationPool");
				return;
			}
			if (applicationId != Guid.Empty)
			{
				MetadataWebServiceApplication applicationById = MetadataWebServiceApplication.GetApplicationById(applicationId);
				if (!(applicationById != null))
				{
					throw new SPException(Resources.GetString("ErrorInvalidApplicationIdQueryString"));
				}
				PartitionSettings partitionSettings = null;
				try
				{
					partitionSettings = applicationById.DatabaseMapper.GetServiceApplicationPartitionSettings();
				}
				catch (TermStoreOperationException)
				{
					partitionSettings = null;
				}
				applicationById.Update(nameTextBox.Text, databaseSection.DatabaseName, databaseSection.DatabaseServer, doSetAuthenticationMode: true, databaseSection.DatabaseUserName, databaseSection.DatabasePassword, doSetFailoverServer: true, databaseSection.FailoverDatabaseServer, sPIisWebServiceApplicationPool, unpublishAllPackages: false, text, reportErrorCheckBox.Enabled, reportErrorCheckBox.Checked, partitionSettings?.cacheCheckIntervalInSeconds ?? PartitionSettings.DefaultCacheCheckInterval, partitionSettings?.maxChannelCacheSize ?? PartitionSettings.DefaultCacheChannelSize);
			}
			else
			{
				MetadataWebServiceApplication.Create(nameTextBox.Text, databaseSection.DatabaseName, databaseSection.DatabaseServer, databaseSection.DatabaseUserName, databaseSection.DatabasePassword, databaseSection.FailoverDatabaseServer, sPIisWebServiceApplicationPool, text, reportErrorCheckBox.Checked, associationCheckBox.Checked, isPartitioned: false, PartitionSettings.DefaultCacheCheckInterval, PartitionSettings.DefaultCacheChannelSize, forceProxyCreation: true);
			}
		}
		catch (InvalidOperationException ex3)
		{
			metadataAppValidation.IsValid = false;
			metadataAppValidation.ErrorMessage = ex3.Message;
			ULS.SendTraceTag(1630823525u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "InvalidOperationException while attempting to create service {0}: Message {1}, callstack {2}", nameTextBox.Text, ex3.Message, ex3.StackTrace);
			return;
		}
		bool flag = true;
		if (!string.IsNullOrEmpty(text))
		{
			flag = TaxonomyDatabaseMapper.ProvisionContentTypeSyndicationHub(new Uri(text));
		}
		CommitPopup(this, !flag, Resources.GetString("ErrorFailedToProvisionHub"));
	}

	private static void CommitPopup(Page page, bool showWarning, string warningMessage)
	{
		if (page == null)
		{
			throw new ArgumentNullException("page");
		}
		page.Response.Clear();
		page.Response.Write("<script type=\"text/javascript\">");
		if (showWarning && !string.IsNullOrEmpty(warningMessage))
		{
			page.Response.Write("window.alert(\"");
			page.Response.Write(SPHttpUtility.HtmlEncode(warningMessage));
			page.Response.Write("\");");
		}
		if (SPContext.Current != null && SPContext.Current.IsPopUI)
		{
			page.Response.Write("window.frameElement.commitPopup();");
		}
		else
		{
			page.Response.Write("window.close();");
		}
		page.Response.Write("</script>");
		page.Response.End();
	}

	internal static void CommitPopup(Page page)
	{
		CommitPopup(page, showWarning: false, null);
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected void CancelButtonClick(object sender, EventArgs e)
	{
		CloseOrRedirect();
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="source"></param>
	/// <param name="args"></param>
	protected void ValidateHubUrl(object source, ServerValidateEventArgs args)
	{
		CommonUtilities.ConfirmNotNull(source, "source");
		CommonUtilities.ConfirmNotNull(args, "args");
		CustomValidator customValidator = (CustomValidator)source;
		TextBox textBox = (TextBox)customValidator.FindControl(customValidator.ControlToValidate);
		bool isValid = true;
		if (textBox.Enabled)
		{
			isValid = CommonValidator.IsValidHubUrl(textBox.Text);
		}
		args.IsValid = isValid;
	}

	private void CloseOrRedirect()
	{
		string value = SPRequestParameterUtility.GetValue<string>(base.Request, "ReturnSelectionPage");
		if (!string.IsNullOrEmpty(value))
		{
			SPUtility.Redirect(value, SPRedirectFlags.Default, Context);
		}
		SPPageContentManager.RegisterStartupScript(Page, typeof(Page), "CloseWindow", "window.close();");
	}

	private void InitializeForCreate()
	{
		reportErrorCheckBox.Checked = true;
		associationCheckBox.Checked = true;
		InitializeHubUrlControls(null);
	}

	private void InitializeForEdit(MetadataWebServiceApplication metadataApp)
	{
		associationCheckBox.Visible = false;
		if (metadataApp.IsPartitioned)
		{
			contentTypeSyncAndProxySection.Visible = false;
		}
		nameTextBox.Text = metadataApp.Name;
		databaseSection.DatabaseName = metadataApp.DatabaseName;
		databaseSection.DatabaseServer = metadataApp.DatabaseServer;
		if (metadataApp.UseWindowsAuthentication)
		{
			databaseSection.UseWindowsAuthentication = true;
		}
		else
		{
			databaseSection.UseWindowsAuthentication = false;
			databaseSection.DatabaseUserName = metadataApp.SqlAuthenticationUserName;
		}
		databaseSection.FailoverDatabaseServer = metadataApp.FailoverServer;
		Uri hubUri = null;
		bool flag = false;
		try
		{
			hubUri = metadataApp.DatabaseMapper.GetContentTypeSyndicationHubLocal(SPServiceApplicationUtilities.DefaultPartitionId);
		}
		catch (TermStoreOperationException)
		{
			flag = true;
		}
		if (!flag)
		{
			InitializeHubUrlControls(hubUri);
		}
		else
		{
			hubUrlTextBox.Enabled = false;
			hubUrlTextBox.Visible = true;
			hubUrlReadonlyLiteral.Visible = false;
		}
		if (metadataApp.ApplicationPool != null)
		{
			applicationPoolSection.SetSelectedApplicationPool(metadataApp.ApplicationPool);
		}
		if (!flag)
		{
			reportErrorCheckBox.Checked = metadataApp.DatabaseMapper.GetIsSyndicationErrorReportEnabledLocal(SPServiceApplicationUtilities.DefaultPartitionId);
		}
		else
		{
			reportErrorCheckBox.Enabled = false;
		}
	}

	private void InitializeHubUrlControls(Uri hubUri)
	{
		if (hubUri != null)
		{
			hubUrlTextBox.Enabled = false;
			hubUrlTextBox.Visible = false;
			hubUrlReadonlyLiteral.Visible = true;
			hubUrlReadonlyLiteral.Text = SPHttpUtility.HtmlEncode(hubUri.ToString());
		}
		else
		{
			hubUrlTextBox.Enabled = true;
			hubUrlTextBox.Visible = true;
			hubUrlReadonlyLiteral.Visible = false;
		}
	}

	private void MetadataApplicationValidationCallback(DelegateValidationControl validationControl)
	{
		string errorMessage = "";
		bool flag = true;
		Guid applicationId = ApplicationId;
		if (applicationId != Guid.Empty)
		{
			MetadataWebServiceApplication applicationById = MetadataWebServiceApplication.GetApplicationById(applicationId);
			if (applicationById != null && databaseSection.DatabaseName.Equals(applicationById.DatabaseName, StringComparison.OrdinalIgnoreCase) && databaseSection.DatabaseServer.Equals(applicationById.DatabaseServer, StringComparison.OrdinalIgnoreCase))
			{
				flag = false;
			}
		}
		bool flag2 = true;
		if (flag)
		{
			flag2 = MetadataWebServiceDatabase.IsDatabaseValid(databaseSection.DatabaseName, databaseSection.DatabaseServer, out errorMessage);
		}
		validationControl.IsValid = flag2;
		if (!flag2)
		{
			validationControl.ErrorMessage = errorMessage;
		}
	}

	private void NameValidationCallback(DelegateValidationControl validationControl)
	{
		string errorMessage = "";
		bool flag = true;
		Guid applicationId = ApplicationId;
		if (applicationId != Guid.Empty)
		{
			MetadataWebServiceApplication applicationById = MetadataWebServiceApplication.GetApplicationById(applicationId);
			if (applicationById != null && nameTextBox.Text.Equals(applicationById.Name, StringComparison.OrdinalIgnoreCase))
			{
				flag = false;
			}
		}
		bool flag2 = true;
		if (flag)
		{
			flag2 = MetadataWebServiceApplication.IsNameValid(nameTextBox.Text, out errorMessage);
		}
		validationControl.IsValid = flag2;
		if (!flag2)
		{
			validationControl.ErrorMessage = errorMessage;
		}
	}

	/// <summary>Reserved for internal use.</summary>
	public ManageMetadataServicePage()
	{
	}
}
