using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.ServiceModel.Security;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public class CredentialPageSection : UserControl
{
	protected PeopleEditor userPicker;

	protected Literal userPickerLiteral;

	protected Literal applicationNameLiteral;

	protected Literal applicationIDLiteral;

	protected CredentialFieldSection CredentialFieldSection;

	protected TextBox TextBoxGroupMembers;

	protected PeopleEditor GroupMembersPicker;

	protected EncodedLiteral LiteralGroupLabel;

	protected Button OkButton;

	private SecureStoreServiceApplicationProxy currentProxy;

	private string applicationTypeForTitle;

	public SecureStoreServiceApplicationProxy CurrentProxy
	{
		get
		{
			if (null == currentProxy)
			{
				throw new ArgumentException("currentProxy");
			}
			return currentProxy;
		}
		set
		{
			currentProxy = value;
		}
	}

	private bool IsPartitioned
	{
		get
		{
			if (CurrentProxy == null)
			{
				throw new InvalidOperationException();
			}
			return SPServiceApplicationProxyUtilities.GetPartitionOptions(CurrentProxy) == SPPartitionOptions.UniquePartitionPerSubscription;
		}
	}

	private bool IsIndividualType
	{
		get
		{
			return (bool)ViewState["IsIndividual"];
		}
		set
		{
			ViewState["IsIndividual"] = value;
		}
	}

	protected IList<TargetApplicationField> FieldList
	{
		get
		{
			return (IList<TargetApplicationField>)ViewState["FieldList"];
		}
		set
		{
			ViewState["FieldList"] = value;
		}
	}

	public string ApplicationTypeForTitle
	{
		get
		{
			return applicationTypeForTitle;
		}
		set
		{
			applicationTypeForTitle = value;
		}
	}

	public string TargetAppId
	{
		get
		{
			return ViewState["TargetAppId"] as string;
		}
		set
		{
			ViewState["TargetAppId"] = value;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		GroupMembersPicker.Visible = true;
		if (!Page.IsPostBack && string.IsNullOrEmpty(TargetAppId))
		{
			ConfigPageForError();
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		GroupMembersPicker.Visible = false;
	}

	public bool SetCredentails(out string errorMessage)
	{
		errorMessage = string.Empty;
		bool result = true;
		try
		{
			string[] fieldValues = CredentialFieldSection.GetFieldValues();
			IList<ISecureStoreCredential> list = new List<ISecureStoreCredential>(fieldValues.Length);
			IList<TargetApplicationField> fieldList = FieldList;
			for (int i = 0; i < fieldValues.Length; i++)
			{
				list.Add(SSSAdminHelper.CreateCredential(fieldValues[i], fieldList[i].CredentialType));
			}
			using SecureStoreCredentialCollection credentials = new SecureStoreCredentialCollection(list);
			if (IsIndividualType)
			{
				PickerEntity pickerEntity = (PickerEntity)userPicker.Entities[0];
				SecureStoreServiceClaim claim = null;
				if (pickerEntity.Claim != null)
				{
					claim = new SecureStoreServiceClaim(pickerEntity.Claim);
				}
				CurrentProxy.SetUserCredentials(TargetAppId, claim, credentials);
			}
			else
			{
				CurrentProxy.SetGroupCredentials(TargetAppId, credentials);
			}
		}
		catch (SecureStoreException ex)
		{
			CredentialFieldSection.InitializeGridView(FieldList);
			errorMessage = ex.Message;
			result = false;
		}
		return result;
	}

	public bool InitializePage(out string errorMessage)
	{
		errorMessage = string.Empty;
		try
		{
			if (SSSAdminHelper.EnsurePrerequisite(CurrentProxy, out errorMessage) != PrerequisiteStatus.fine)
			{
				ConfigPageForError();
				return false;
			}
			TargetApplication application = CurrentProxy.GetApplication(TargetAppId);
			if (application == null)
			{
				ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Cannot get Target Application " + TargetAppId);
				errorMessage = string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_TargetAppNotFound"), new object[1] { TargetAppId });
				ConfigPageForError();
				return false;
			}
			applicationNameLiteral.Text = application.FriendlyName;
			applicationIDLiteral.Text = application.ApplicationId;
			if (IsPartitioned)
			{
				GroupMembersPicker.ForceClaims = false;
			}
			CheckApplicationType(application.Type);
			FieldList = CurrentProxy.GetApplicationFields(TargetAppId);
			CredentialFieldSection.InitializeGridView(FieldList);
			return true;
		}
		catch (SecureStoreException ex)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Failed to retrieve credential field values due to errors: " + ex.Message);
			errorMessage = ex.Message;
			return false;
		}
		catch (SecurityNegotiationException)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "The current user does not have the corresponding access right for secure store service application.");
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
			return false;
		}
	}

	private void CheckApplicationType(TargetApplicationType appType)
	{
		if (SSSAdminHelper.IsIndividualType(appType))
		{
			IsIndividualType = true;
			ApplicationTypeForTitle = string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_PageTitleSecureStoreApplicatonType"), new object[1] { Resources.ResourceManager.GetString("SSSAdmin_PageTitleIndividualType") });
			ShowPeoplePicker(visible: true);
			userPicker.ForceClaims = true;
			TextBoxGroupMembers.Visible = false;
			LiteralGroupLabel.Visible = false;
		}
		else
		{
			IsIndividualType = false;
			ApplicationTypeForTitle = string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_PageTitleSecureStoreApplicatonType"), new object[1] { Resources.ResourceManager.GetString("SSSAdmin_PageTitleGroupType") });
			ShowPeoplePicker(visible: false);
			ResolveGroupMembers();
		}
	}

	private void ResolveGroupMembers()
	{
		IList<SecureStoreServiceClaim> applicationGroupClaims = CurrentProxy.GetApplicationGroupClaims(TargetAppId);
		GroupMembersPicker.UpdateEntities(SSSAdminHelper.ConstructPickerEntityList(applicationGroupClaims));
		GroupMembersPicker.Validate();
		StringBuilder stringBuilder = new StringBuilder(200);
		bool flag = true;
		foreach (PickerEntity resolvedEntity in GroupMembersPicker.ResolvedEntities)
		{
			if (flag)
			{
				flag = false;
			}
			else
			{
				stringBuilder.Append(", ");
			}
			stringBuilder.Append(resolvedEntity.DisplayText);
		}
		TextBoxGroupMembers.Text = SPHttpUtility.HtmlEncode(stringBuilder.ToString());
	}

	private void ConfigPageForError()
	{
		ApplicationTypeForTitle = Resources.ResourceManager.GetString("SSSAdmin_PageTitleError");
		ShowPeoplePicker(visible: false);
		if (SPUtility.ContextCompatibilityLevel == 14)
		{
			((DialogMaster)Page.Master).OkButton.Enabled = false;
		}
		else
		{
			OkButton.Enabled = false;
		}
		CredentialFieldSection.InitializeGridView(FieldList);
	}

	private void ShowPeoplePicker(bool visible)
	{
		userPickerLiteral.Visible = visible;
		userPicker.Visible = visible;
	}

	public CredentialPageSection()
	{
	}
}
