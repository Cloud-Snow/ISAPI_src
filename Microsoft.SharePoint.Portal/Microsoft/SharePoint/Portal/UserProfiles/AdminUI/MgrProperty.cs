using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Portal.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class MgrProperty : ProfileAdminPage
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError1;

	protected LabelLoc lblPageDescription;

	private ProfileType m_propProfileType;

	internal ProfileSubtype m_subtypeSelection;

	private ICollection m_SubtypeCollection;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public MgrProperty()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		m_propProfileType = ProfileType.User;
		string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ProfileType");
		if (value == "Organization")
		{
			m_propProfileType = ProfileType.Organization;
		}
		string value2 = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ProfileSubtypeType");
		_FillSubtypeCollection();
		if (value2 != null && value2.Length > 0 && m_SubtypeCollection != null)
		{
			foreach (ProfileSubtype item in m_SubtypeCollection)
			{
				if (item.Name.Equals(value2))
				{
					m_subtypeSelection = item;
					break;
				}
			}
		}
		string value3 = SPRequestParameterUtility.GetValue<string>(base.Request, "__ActionProp__", SPRequestParameterSource.Form);
		if (value3 != null && value3.Trim().Length > 0)
		{
			string value4 = SPRequestParameterUtility.GetValue<string>(base.Request, "__Action__", SPRequestParameterSource.Form);
			string value5 = SPRequestParameterUtility.GetValue<string>(base.Request, "__IsSection__", SPRequestParameterSource.Form);
			bool fIsSection = false;
			if (value5 != null && value5.Trim().Length > 0 && value5.Equals(bool.TrueString))
			{
				fIsSection = true;
			}
			if (value4 != null && value4.Trim().Length > 0)
			{
				switch (value4)
				{
				case "Edit":
				{
					string value6 = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ApplicationID");
					string text = SPHttpUtility.UrlKeyValueEncode("ProfileType", value) + "&" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", value6);
					if (m_subtypeSelection != null)
					{
						text = text + "&" + SPHttpUtility.UrlKeyValueEncode("ProfileSubtypeType", m_subtypeSelection.Name);
					}
					AdminUIGlobal.Redirect(this, HttpEncodingUtility.UrlPathEncode("EditProperty.aspx") + "?" + SPHttpUtility.UrlKeyValueEncode("Name", value3) + "&" + SPHttpUtility.UrlKeyValueEncode("IsSection", value5) + "&" + text);
					break;
				}
				case "Delete":
					DeleteProperty(value3, fIsSection);
					break;
				case "MoveUp":
					MoveProperty(value3, fIsSection, fUpOrDown: true);
					break;
				case "MoveDown":
					MoveProperty(value3, fIsSection, fUpOrDown: false);
					break;
				}
			}
		}
		InitializeComponent();
		base.OnInit(e);
	}

	protected override void OnLoad(EventArgs e)
	{
		if (m_propProfileType == ProfileType.Organization)
		{
			PageTitle1.LocId = LocStringId.ProfileAdmin_MgrOrgProfileProperty_PageTitle_Text;
			PageHeader1.LocId = LocStringId.ProfileAdmin_MgrOrgProfileProperty_PageTitle_Text;
			lblPageDescription.Text = SPHttpUtility.NoEncode(StringResourceManager.GetString(LocStringId.ProfileAdmin_MgrOrgProfileProperty_PageDescription_Text));
		}
		base.OnLoad(e);
	}

	private void InitializeComponent()
	{
	}

	private void DeleteProperty(string strName, bool fIsSection)
	{
		try
		{
			UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
			ProfileSubtypeManager profileSubtypeManager = ProfileSubtypeManager.Get(currentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
			if (m_subtypeSelection != null)
			{
				profileSubtypeManager.GetProfileSubtype(m_subtypeSelection.Name).Properties?.RemoveByName(strName, fIsSection);
			}
			else if (m_SubtypeCollection != null)
			{
				ProfileSubtype profileSubtype = null;
				IEnumerator enumerator = m_SubtypeCollection.GetEnumerator();
				if (enumerator != null && enumerator.MoveNext())
				{
					profileSubtype = (ProfileSubtype)enumerator.Current;
				}
				if (profileSubtype != null)
				{
					profileSubtypeManager.GetProfileSubtype(profileSubtype.Name).Properties?.RemoveByName(strName, fIsSection);
				}
			}
			string valueCheckType = SPRequestParameterUtility.GetValueCheckType<Guid>(HttpContext.Current.Request, "ApplicationID");
			string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ProfileType");
			string text = SPHttpUtility.UrlKeyValueEncode("ProfileType", value) + "&" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", valueCheckType);
			if (m_subtypeSelection != null)
			{
				text = text + "&" + SPHttpUtility.UrlKeyValueEncode("ProfileSubtypeType", m_subtypeSelection.Name);
			}
			AdminUIGlobal.Redirect(this, HttpEncodingUtility.UrlPathEncode("MgrProperty.aspx") + "?" + text);
		}
		catch (UnauthorizedAccessException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_ActionAccessDenied_Text;
		}
		catch (NoJobServerException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_NoJobServerEntry_Text;
		}
		catch (ImportInProgressException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_ImportInProgress_NoUpdateAllowedError_Text;
		}
		catch (UpdateSystemFieldException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_EditProperty_SystemFieldUpdate_Error_Text;
		}
		catch (PropertyNotDefinedException)
		{
			PageLevelError1.ErrorTextLocId = (fIsSection ? LocStringId.ProfileAdmin_EditProperty_SectionNotFound_Error_Text : LocStringId.ProfileAdmin_EditProperty_PropNotFound_Error_Text);
		}
		catch (PropertyInUseException ex6)
		{
			PageLevelError1.ErrorText = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ProfileAdmin_RemoveProperty_InUse_ERROR_Text), new object[1] { ex6.ExtraInfo });
		}
		catch (Exception ex7)
		{
			ULS.SendTraceTag(929593654u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MgrProperty.DeleteProperty(): {0}.", ex7);
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_MgrProfileProperty_DELETE_ERROR_Text;
		}
	}

	private void MoveProperty(string strName, bool fIsSection, bool fUpOrDown)
	{
		UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
		ProfileSubtypeManager profileSubtypeManager = ProfileSubtypeManager.Get(currentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
		if (m_subtypeSelection != null)
		{
			ProfileSubtypePropertyManager properties = profileSubtypeManager.GetProfileSubtype(m_subtypeSelection.Name).Properties;
			if (properties != null)
			{
				MovePropertyInPropertyCollection(properties, strName, fIsSection, fUpOrDown);
			}
		}
		else
		{
			if (m_SubtypeCollection == null)
			{
				return;
			}
			ProfileSubtype profileSubtype = null;
			IEnumerator enumerator = m_SubtypeCollection.GetEnumerator();
			if (enumerator != null && enumerator.MoveNext())
			{
				profileSubtype = (ProfileSubtype)enumerator.Current;
			}
			if (profileSubtype != null)
			{
				ProfileSubtypePropertyManager properties2 = profileSubtypeManager.GetProfileSubtype(profileSubtype.Name).Properties;
				if (properties2 != null)
				{
					MovePropertyInPropertyCollection(properties2, strName, fIsSection, fUpOrDown);
				}
			}
		}
	}

	private void MovePropertyInPropertyCollection(ProfileSubtypePropertyManager propManager, string strName, bool fIsSection, bool fUpOrDown)
	{
		try
		{
			ProfileSubtypeProperty profileSubtypeProperty = null;
			ProfileSubtypeProperty profileSubtypeProperty2 = null;
			foreach (ProfileSubtypeProperty item in propManager.PropertiesWithSection)
			{
				if (item.Name == "SPS-MasterAccountName" || item.Name == "SPS-ResourceAccountName")
				{
					continue;
				}
				profileSubtypeProperty2 = (fUpOrDown ? item : profileSubtypeProperty);
				if (profileSubtypeProperty != null && StringSupport.StringCompareInvariantCulture(profileSubtypeProperty2.Name, strName, ignoreCase: true) == 0 && profileSubtypeProperty2.IsSection == fIsSection)
				{
					if (profileSubtypeProperty.DisplayOrder == item.DisplayOrder)
					{
						FixDisplayOrder(propManager, profileSubtypeProperty, item);
					}
					int displayOrder = profileSubtypeProperty.DisplayOrder;
					propManager.SetDisplayOrderByName(profileSubtypeProperty.Name, profileSubtypeProperty.IsSection, item.DisplayOrder);
					propManager.SetDisplayOrderByName(item.Name, item.IsSection, displayOrder);
				}
				profileSubtypeProperty = item;
			}
			propManager.CommitDisplayOrder();
		}
		catch (UnauthorizedAccessException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_ActionAccessDenied_Text;
		}
		catch (PropertyNotDefinedException)
		{
			PageLevelError1.ErrorTextLocId = (fIsSection ? LocStringId.ProfileAdmin_EditProperty_SectionNotFound_Error_Text : LocStringId.ProfileAdmin_EditProperty_PropNotFound_Error_Text);
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(929593655u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MgrProperty.MoveProperty(): {0}.", ex3);
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_MgrProfileProperty_UpdateDisplayOrder_ERROR_Text;
		}
	}

	private static void FixDisplayOrder(ProfileSubtypePropertyManager propManager, ProfileSubtypeProperty prevProp, ProfileSubtypeProperty p)
	{
		ULS.SendTraceTag(4322760u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Detected two properties with the same display order. Property {0}, property {1}, display order {2}.", p.Name, prevProp.Name, p.DisplayOrder);
		HashSet<int> hashSet = new HashSet<int>();
		int num = 0;
		checked
		{
			foreach (ProfileSubtypeProperty item in propManager.PropertiesWithSection)
			{
				if (!hashSet.Add(item.DisplayOrder))
				{
					hashSet.Add(num + 1);
					propManager.SetDisplayOrderByName(item.Name, item.IsSection, num + 1);
					ULS.SendTraceTag(4322761u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Set new display order for property {0}. Display order = {1}", item.Name, item.DisplayOrder);
				}
				num = item.DisplayOrder;
			}
		}
	}

	private void _FillSubtypeCollection()
	{
		UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
		ProfileSubtypeManager profileSubtypeManager = ProfileSubtypeManager.Get(currentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
		if (profileSubtypeManager != null)
		{
			m_SubtypeCollection = profileSubtypeManager.GetSubtypesForProfileType(m_propProfileType);
		}
	}
}
