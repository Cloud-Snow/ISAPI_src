using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Security.Permissions;
using System.Threading;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the membership manager.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class MembershipManager : PrivacyItemManagerBase<Membership>
{
	/// <summary>Gets the default privacy policy.</summary>
	public override PrivacyPolicyItem DefaultPolicy
	{
		get
		{
			throw new PrivacyItemException(StringResourceManager.GetString("Exception_mylinks_cs9"));
		}
	}

	/// <summary>Gets a membership in a specified member group.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.UserProfiles.Membership" /> object representing the membership.</returns>
	/// <param name="memberGroup">A <see cref="T:Microsoft.Office.Server.UserProfiles.MemberGroup" /> object representing a member group.</param>
	public Membership this[MemberGroup memberGroup]
	{
		get
		{
			if (memberGroup == null)
			{
				throw new ArgumentNullException("memberGroup");
			}
			Membership[] items = GetItems();
			foreach (Membership membership in items)
			{
				if (membership.MembershipGroup.Id.Equals(memberGroup.Id))
				{
					return membership;
				}
			}
			m_objOwnerProfile.PrivacyItemLoader.Refresh();
			Membership[] items2 = GetItems();
			foreach (Membership membership2 in items2)
			{
				if (membership2.MembershipGroup.Id.Equals(memberGroup.Id))
				{
					return membership2;
				}
			}
			throw new PrivacyItemNotFoundException(StringResourceManager.GetString("Exception_mylinks_cs10"));
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.MembershipManager" /> class.</summary>
	/// <param name="userProfile">The <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> object of the membership manager.</param>
	public MembershipManager(UserProfile userProfile)
		: base(userProfile, Microsoft.Office.Server.UserProfiles.InternalQueryType.Memberships)
	{
	}

	internal override Membership[] GetItemsFromPrivacyItemLoader(Microsoft.Office.Server.UserProfiles.PrivacyItemLoader privacyItemLoader, Privacy privacyLevel)
	{
		return privacyItemLoader.GetMemberships(privacyLevel).ToArray();
	}

	/// <summary>Returns the names of user profile membership groups.</summary>
	/// <returns>A  collection of strings containing the group names.</returns>
	public override StringCollection GetGroupList()
	{
		StringCollection stringCollection = new StringCollection();
		stringCollection.Add(Microsoft.Office.Server.UserProfiles.QuickLinksConstants.LocString_DistributionListsGroup);
		stringCollection.Add(Microsoft.Office.Server.UserProfiles.QuickLinksConstants.LocString_TeamSitesGroup);
		AppendUniqueGroupList(stringCollection);
		return stringCollection;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="dataTable"></param>
	protected internal override void ModifyDataTable(DataTable dataTable)
	{
		dataTable.Columns.Add("LinkMemberGroupId", typeof(long));
		dataTable.Columns.Add("MemberCount", typeof(int));
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="dataRow">.
	/// </param>
	/// <param name="privacyItem"></param>
	protected internal override void ModifyDataRow(DataRow dataRow, Membership privacyItem)
	{
		dataRow["LinkMemberGroupId"] = privacyItem.MembershipGroup.Id;
		dataRow["MemberCount"] = privacyItem.MembershipGroup.Count;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="item1"></param>
	/// <param name="item2"></param>
	protected internal override bool RepresentedObjectEquals(Membership item1, Membership item2)
	{
		return item1.MembershipGroup.Id.Equals(item2.MembershipGroup.Id);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="item"></param>
	protected internal override object RepresentedObjectUniqueIdentifier(Membership item)
	{
		return item.MembershipGroup.Id;
	}

	internal static MemberGroup GetMemberGroupForMembership(Membership membership)
	{
		return membership.MembershipGroup;
	}

	/// <summary>Creates a membership.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.UserProfiles.Membership" /> object that represents the membership.</returns>
	/// <param name="memberGroup">A <see cref="T:Microsoft.Office.Server.UserProfiles.MemberGroup" /> object that represents the membership group.</param>
	/// <param name="groupType">A <see cref="T:Microsoft.Office.Server.UserProfiles.MembershipGroupType" /> value that specifies the type of the membership group.</param>
	/// <param name="groupName">A string that contains the name of the membership group.</param>
	/// <param name="privacyLevel">A <see cref="T:Microsoft.Office.Server.UserProfiles.Privacy" /> value that specifies the privacy level of the membership.</param>
	public Membership Create(MemberGroup memberGroup, MembershipGroupType groupType, string groupName, Privacy privacyLevel)
	{
		return new Membership(m_objOwnerProfile, memberGroup, groupType, groupName, privacyLevel);
	}

	/// <summary>Returns a dataset of user profile memberships with a specified sorting.</summary>
	/// <returns>An object that represents the dataset.</returns>
	/// <param name="sortType">A <see cref="T:Microsoft.Office.Server.UserProfiles.MembershipSortType" /> value that specifies how to sort the memberships.</param>
	public DataSet GetDataSet(MembershipSortType sortType)
	{
		return GetDataSet(Privacy.Private, sortType);
	}

	/// <summary>Returns a dataset of user profile memberships with a specified privacy level and sorting.</summary>
	/// <returns>An object that represents the dataset.</returns>
	/// <param name="privacyLevel">A <see cref="T:Microsoft.Office.Server.UserProfiles.Privacy" /> value that specifies the privacy level of the memberships.</param>
	/// <param name="sortType">A <see cref="T:Microsoft.Office.Server.UserProfiles.MembershipSortType" /> value that specifies how to sort the memberships.</param>
	public DataSet GetDataSet(Privacy privacyLevel, MembershipSortType sortType)
	{
		return GetDataSet(privacyLevel, GetComparisonDelegate(sortType));
	}

	/// <summary>Returns the user profile memberships with a specified sorting.</summary>
	/// <returns>An array of <see cref="T:Microsoft.Office.Server.UserProfiles.Membership" /> objects that represent the memberships.</returns>
	/// <param name="sortType">A <see cref="T:Microsoft.Office.Server.UserProfiles.MembershipSortType" /> value that specifies how to sort the memberships.</param>
	public Membership[] GetItems(MembershipSortType sortType)
	{
		return GetItems(Privacy.Private, GetComparisonDelegate(sortType));
	}

	/// <summary>Returns the user profile memberships with a specified privacy level and sorting.</summary>
	/// <returns>An array of <see cref="T:Microsoft.Office.Server.UserProfiles.Membership" /> objects that represent the memberships.</returns>
	/// <param name="privacyLevel">A <see cref="T:Microsoft.Office.Server.UserProfiles.Privacy" /> value that specifies the privacy level of the memberships.</param>
	/// <param name="sortType">A <see cref="T:Microsoft.Office.Server.UserProfiles.MembershipSortType" /> value that specifies how to sort the memberships.</param>
	public Membership[] GetItems(Privacy privacyLevel, MembershipSortType sortType)
	{
		return GetItems(privacyLevel, GetComparisonDelegate(sortType));
	}

	internal static Comparison<Membership> GetComparisonDelegate(MembershipSortType sortType)
	{
		return sortType switch
		{
			MembershipSortType.Size => CompareByGroupAndSize, 
			_ => PrivacyItemManagerBase<Membership>.CompareByGroupAndTitle, 
		};
	}

	internal static int CompareByGroupAndSize(Membership membership1, Membership membership2)
	{
		int num = string.Compare(membership1.Group, membership2.Group, ignoreCase: true, Thread.CurrentThread.CurrentCulture);
		if (num != 0)
		{
			return num;
		}
		return membership1.MembershipGroup.m_nMemberCount.CompareTo(membership2.MembershipGroup.m_nMemberCount);
	}

	/// <summary>Returns the common memberships the current user shares with the user profiles.</summary>
	/// <returns>An array of <see cref="T:Microsoft.Office.Server.UserProfiles.MemberGroup" /> objects that represent the common membership groups.</returns>
	public MemberGroup[] GetCommonMemberships()
	{
		List<Membership> commonMemberships = m_objOwnerProfile.PrivacyItemLoader.GetCommonMemberships(Privacy.Private);
		List<MemberGroup> list = commonMemberships.ConvertAll<MemberGroup>(GetMemberGroupForMembership);
		return list.ToArray();
	}
}
