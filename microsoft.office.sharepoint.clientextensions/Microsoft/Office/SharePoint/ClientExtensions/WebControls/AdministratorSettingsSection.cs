using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public class AdministratorSettingsSection : UserControl
{
	protected PeopleEditor administratorPicker;

	protected PeopleEditor groupPicker;

	protected PeopleEditor ticketRedeemerPicker;

	protected InputFormSection idGroupMembers;

	protected InputFormSection idTicketRedeemers;

	protected EncodedLiteral TargetAppAdminDescription;

	private IList<SecureStoreServiceClaim> adminClaims;

	private TargetApplicationClaims applicationClaims;

	public bool IsPartitioned
	{
		get
		{
			if (ViewState["IsPartitioned"] == null)
			{
				return false;
			}
			return (bool)ViewState["IsPartitioned"];
		}
		set
		{
			ViewState["IsPartitioned"] = value;
		}
	}

	private bool HasSystemClaim
	{
		get
		{
			if (ViewState["HasSystemClaim"] == null)
			{
				return false;
			}
			return (bool)ViewState["HasSystemClaim"];
		}
		set
		{
			ViewState["HasSystemClaim"] = value;
		}
	}

	public AdminMode ControlMode
	{
		get
		{
			if (ViewState["ControlMode"] == null)
			{
				return AdminMode.Create;
			}
			return (AdminMode)ViewState["ControlMode"];
		}
		set
		{
			ViewState["ControlMode"] = value;
		}
	}

	public string ServiceAppId => Page.Request["AppId"];

	public bool IsSettingPermission
	{
		get
		{
			if (ViewState["IsSettingPermission"] == null)
			{
				return false;
			}
			return (bool)ViewState["IsSettingPermission"];
		}
		set
		{
			ViewState["IsSettingPermission"] = value;
		}
	}

	public IList<SecureStoreServiceClaim> AdminClaims
	{
		get
		{
			return adminClaims;
		}
		set
		{
			adminClaims = value;
		}
	}

	public TargetApplicationClaims CurrentApplicationClaims
	{
		get
		{
			return applicationClaims;
		}
		set
		{
			applicationClaims = value;
		}
	}

	public TargetApplicationType CurrentApplicationType
	{
		get
		{
			return (TargetApplicationType)ViewState["ApplicationType"];
		}
		set
		{
			ViewState["ApplicationType"] = value;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		bool flag = false;
		bool flag2 = true;
		if (IsPartitioned)
		{
			administratorPicker.ForceClaims = false;
			groupPicker.ForceClaims = false;
			ticketRedeemerPicker.ForceClaims = false;
		}
		if (IsSettingPermission)
		{
			idTicketRedeemers.Visible = false;
			idGroupMembers.Visible = false;
		}
		else
		{
			flag = SSSAdminHelper.IsIndividualType(CurrentApplicationType);
			groupPicker.Visible = !flag;
			idGroupMembers.Visible = !flag;
			flag2 = SSSAdminHelper.IsTicketingType(CurrentApplicationType);
			ticketRedeemerPicker.Visible = flag2;
			idTicketRedeemers.Visible = flag2;
		}
		if (Page.IsPostBack)
		{
			return;
		}
		if (IsSettingPermission)
		{
			administratorPicker.UpdateEntities(SSSAdminHelper.ConstructPickerEntityList(adminClaims));
		}
		else if (ControlMode == AdminMode.Edit)
		{
			administratorPicker.UpdateEntities(SSSAdminHelper.ConstructPickerEntityList(applicationClaims.AdministratorClaims));
			if (!flag)
			{
				groupPicker.UpdateEntities(SSSAdminHelper.ConstructPickerEntityList(applicationClaims.GroupClaims, out var hasSystemClaim));
				if (hasSystemClaim)
				{
					HasSystemClaim = true;
				}
			}
			if (flag2)
			{
				ticketRedeemerPicker.UpdateEntities(SSSAdminHelper.ConstructPickerEntityList(applicationClaims.TicketRedeemerClaims));
			}
		}
		if (IsPartitioned)
		{
			TargetAppAdminDescription.Text = Resources.ResourceManager.GetString("SSSAdmin_TargetAppAdminsDescription", CultureInfo.CurrentUICulture);
		}
	}

	public TargetApplicationClaims GetApplicationClaims()
	{
		administratorPicker.Validate();
		if (IsSettingPermission)
		{
			try
			{
				List<SecureStoreServiceClaim> list = new List<SecureStoreServiceClaim>();
				ConstructClaimsBasedOnPickerEntities(list, administratorPicker.ResolvedEntities);
				return new TargetApplicationClaims(list, null, null);
			}
			catch (SecureStoreException ex)
			{
				SPUtility.TransferToErrorPage(ex.Message);
			}
			return null;
		}
		return ConstructClaims(CurrentApplicationType);
	}

	private TargetApplicationClaims ConstructClaims(TargetApplicationType appType)
	{
		List<SecureStoreServiceClaim> list = new List<SecureStoreServiceClaim>();
		ConstructClaimsBasedOnPickerEntities(list, administratorPicker.ResolvedEntities);
		List<SecureStoreServiceClaim> list2 = null;
		if (!SSSAdminHelper.IsIndividualType(appType))
		{
			groupPicker.Validate();
			list2 = new List<SecureStoreServiceClaim>();
			ConstructClaimsBasedOnPickerEntities(list2, groupPicker.ResolvedEntities);
			if (HasSystemClaim)
			{
				list2.Add(SecureStoreServiceClaim.SystemClaim);
			}
		}
		List<SecureStoreServiceClaim> list3 = null;
		if (SSSAdminHelper.IsTicketingType(appType))
		{
			ticketRedeemerPicker.Validate();
			list3 = new List<SecureStoreServiceClaim>();
			ConstructClaimsBasedOnPickerEntities(list3, ticketRedeemerPicker.ResolvedEntities);
		}
		return new TargetApplicationClaims(list, list2, list3);
	}

	private static void ConstructClaimsBasedOnPickerEntities(List<SecureStoreServiceClaim> claimList, ArrayList entityList)
	{
		if (claimList == null)
		{
			throw new ArgumentNullException("claimList");
		}
		if (entityList == null)
		{
			throw new ArgumentNullException("entityList");
		}
		foreach (PickerEntity entity in entityList)
		{
			if (entity.Claim == null)
			{
				ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Claim is null on the resolved pickerentity.");
				throw new InvalidOperationException(Resources.ResourceManager.GetString("SSSAdmin_CannotFinishOperation", CultureInfo.CurrentUICulture));
			}
			SecureStoreServiceClaim item = new SecureStoreServiceClaim(entity.Claim);
			claimList.Add(item);
		}
	}

	public AdministratorSettingsSection()
	{
	}
}
