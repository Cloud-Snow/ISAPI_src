using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Portal.ClaimProviders;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ProfilesQueryControl : SimpleQueryControl
{
	private const int _maxSize = 200;

	private ProfileSearchFlags m_profileSearchFlags;

	private OrganizationClaimHierarchyProvider m_hiearchyProvider;

	public ProfileSearchFlags ProfileSearchFlags
	{
		get
		{
			return m_profileSearchFlags;
		}
		set
		{
			m_profileSearchFlags = value;
		}
	}

	public SPClaimHierarchyProvider HierarchyProvider
	{
		get
		{
			if (m_hiearchyProvider == null)
			{
				m_hiearchyProvider = new OrganizationClaimHierarchyProvider();
			}
			return m_hiearchyProvider;
		}
	}

	public ProfilesQueryControl()
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		base.SearchColumnNames.Clear();
		if ((ProfileSearchFlags & ProfileSearchFlags.User) != 0)
		{
			base.SearchColumnNames.Add(ProfileType.User.ToString());
		}
		if ((ProfileSearchFlags & ProfileSearchFlags.Organization) != 0)
		{
			base.SearchColumnNames.Add(ProfileType.Organization.ToString());
		}
		if ((ProfileSearchFlags & ProfileSearchFlags.MemberGroup) != 0)
		{
			base.SearchColumnNames.Add(ProfileType.Group.ToString());
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		if (base.ColumnList != null && base.PickerDialog != null && base.PickerDialog.EditorControl != null && base.PickerDialog.EditorControl is ProfilesEditor { DefaultProfileType: not (ProfileType)0 } profilesEditor)
		{
			int num = base.SearchColumnNames.IndexOf(profilesEditor.DefaultProfileType.ToString());
			if (num != -1)
			{
				base.ColumnList.SelectedIndex = num;
			}
		}
	}

	protected override int IssueQuery(string search, string groupName, int pageIndex, int pageSize)
	{
		return IssueQuery(search, groupName, string.Empty, string.Empty, pageIndex, pageSize);
	}

	protected override int IssueQuery(string search, string groupName, string providerID, string hierarchynodeID, int pageIndex, int pageSize)
	{
		ProfilesEditor profilesEditor = base.PickerDialog.EditorControl as ProfilesEditor;
		string[] array = search.Split(' ');
		ProfileManagerBase profileManagerBase = null;
		OrganizationProfileManager organizationProfileManager = new OrganizationProfileManager(profilesEditor.CurrentUserProfileApplicationProxy, profilesEditor.CurrentPartitionID);
		ProfileSearchFlags sFlags = (ProfileSearchFlags)0;
		if (groupName.Equals(ProfileType.User.ToString()))
		{
			profileManagerBase = new UserProfileManager(profilesEditor.CurrentUserProfileApplicationProxy, profilesEditor.CurrentPartitionID);
			sFlags = ProfileSearchFlags.User;
		}
		else if (groupName.Equals(ProfileType.Organization.ToString()))
		{
			profileManagerBase = organizationProfileManager;
			sFlags = ProfileSearchFlags.Organization;
		}
		else if (groupName.Equals(ProfileType.Group.ToString()))
		{
			sFlags = ProfileSearchFlags.MemberGroup;
		}
		OrganizationProfile organizationProfile = null;
		if (!string.IsNullOrEmpty(hierarchynodeID))
		{
			try
			{
				organizationProfile = organizationProfileManager.GetOrganizationProfile(long.Parse(hierarchynodeID, CultureInfo.InvariantCulture));
			}
			catch (FormatException)
			{
				organizationProfile = null;
			}
			catch (OrganizationNotFoundException)
			{
				organizationProfile = null;
			}
		}
		ProfileBase[] array2 = null;
		array2 = ((profileManagerBase == null || organizationProfile == null) ? ProfileSearchManager.GetProfileSearchManager(profilesEditor.CurrentUserProfileApplicationProxy, profilesEditor.CurrentPartitionID).Search(array, sFlags) : profileManagerBase.Search(organizationProfile, array));
		if (array2 == null || array2.Length == 0)
		{
			return 0;
		}
		List<SPProviderHierarchyTree> list = new List<SPProviderHierarchyTree>();
		SPProviderHierarchyTree sPProviderHierarchyTree = new SPProviderHierarchyTree(m_hiearchyProvider.Name);
		sPProviderHierarchyTree.Name = m_hiearchyProvider.Name;
		list.Add(sPProviderHierarchyTree);
		sPProviderHierarchyTree = new SPProviderHierarchyTree(m_hiearchyProvider.Name);
		sPProviderHierarchyTree.Name = m_hiearchyProvider.Name;
		ProfileBase[] array3 = array2;
		foreach (ProfileBase profile in array3)
		{
			PickerEntity pickerEntity = new PickerEntity();
			ClaimProvider.FillPickerEntity(profile, pickerEntity);
			sPProviderHierarchyTree.AddEntity(pickerEntity);
		}
		list.Add(sPProviderHierarchyTree);
		if (array2.Length >= 200)
		{
			base.PickerDialog.ErrorMessage = StringResourceManager.GetString(LocStringId.ProfilesSearch_TooManyResults_Error);
			base.PickerDialog.SetResults(list.ToArray());
		}
		else
		{
			SPProviderHierarchyTree sPProviderHierarchyTree2 = new SPProviderHierarchyTree(m_hiearchyProvider.Name);
			sPProviderHierarchyTree2.Name = m_hiearchyProvider.Name;
			OrganizationClaimHierarchyProvider.FillHierarchy(profilesEditor.CurrentUserProfileApplicationProxy, profilesEditor.CurrentPartitionID, list, sPProviderHierarchyTree2);
			base.PickerDialog.SetResults(new SPProviderHierarchyTree[1] { sPProviderHierarchyTree2 });
		}
		return array2.Length;
	}
}
