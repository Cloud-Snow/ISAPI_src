using System;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a quick link.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class QuickLink : PrivacyItem
{
	private string m_strContentClass = "";

	/// <summary>Gets a value indicating whether the URL property of a specified link is editable.</summary>
	/// <returns>true if the URL property of a specified link is editable; otherwise, false.</returns>
	public override bool IsUrlEditable
	{
		get
		{
			if (m_bIsNewLink || base.ID >= 0)
			{
				if (m_strContentClass != null && m_strContentClass.Length != 0 && !(m_strContentClass == "Document"))
				{
					return m_objOwnerProfile.ProfileManager.IsProfileAdmin;
				}
				return true;
			}
			return false;
		}
	}

	public override bool IsTitleEditable
	{
		get
		{
			if (!m_bIsNewLink)
			{
				return base.ID >= 0;
			}
			return true;
		}
	}

	internal override bool IsUrlRequired => true;

	internal override bool IsTitleRequired => true;

	public override PrivacyPolicyItem Policy => GetPrivacyPolicy(PrivacyPolicyIdConstants.MyLinksOnMySite);

	/// <summary>Gets or sets the group name by which a link is organized.</summary>
	/// <returns>String. The group name by which a link is organized.</returns>
	public QuickLinkGroupType GroupType
	{
		get
		{
			return (QuickLinkGroupType)base.GroupTypeInternal;
		}
		set
		{
			base.GroupTypeInternal = value;
		}
	}

	protected internal override Type ValidGroupEnumType => typeof(QuickLinkGroupType);

	public bool IsBestBet
	{
		get
		{
			return GroupType == QuickLinkGroupType.BestBet;
		}
		set
		{
			GroupType = QuickLinkGroupType.BestBet;
		}
	}

	/// <summary>Gets or sets the icon that is displayed.</summary>
	/// <returns>String. The type of content source to which the quick link refers.</returns>
	public string ContentClass
	{
		get
		{
			return m_strContentClass;
		}
		set
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(m_objOwnerProfile);
			m_strContentClass = PrivacyItem.ValidatedString(value, 200, bIsRequired: false);
			SetContentClassIfDocument();
		}
	}

	internal QuickLink(UserProfile ownerProfile, string strTitle, string strUrl, QuickLinkGroupType groupType, string strGroup, Privacy privacyLevel)
		: base(ownerProfile)
	{
		InitializeNewPrivacyItem(strTitle, strUrl, groupType, strGroup, privacyLevel);
		Commit();
	}

	internal QuickLink(UserProfile ownerProfile, SqlDataReader reader)
		: base(ownerProfile, reader)
	{
	}

	/// <param name="dataReader"></param>
	protected override void SetPropertyValues(SqlDataReader dataReader)
	{
		m_strTitle = dataReader.GetString(5);
		m_strUrl = dataReader.GetString(6);
		m_strContentClass = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(dataReader.GetValue(7));
		base.SetPropertyValues(dataReader);
	}

	/// <param name="cmd"></param>
	protected internal override void AddCustomCommitFields(SqlCommand cmd)
	{
		cmd.Parameters.Add("@PageURL", SqlDbType.NVarChar, 2048).Value = m_strUrl;
		cmd.Parameters.Add("@Title", SqlDbType.NVarChar, 500).Value = m_strTitle;
		cmd.Parameters.Add("@ContentClass", SqlDbType.NVarChar, 200).Value = m_strContentClass;
	}

	/// <summary>Saves the changes made to a quick link to the user profile data store.</summary>
	public override void Commit()
	{
		QuickLink[] items = m_objOwnerProfile.QuickLinks.GetItems();
		if (items != null)
		{
			QuickLink[] array = items;
			foreach (QuickLink quickLink in array)
			{
				if (quickLink.ID != base.ID && quickLink.Title.Equals(base.Title, StringComparison.OrdinalIgnoreCase) && quickLink.Url.Equals(base.Url, StringComparison.OrdinalIgnoreCase) && quickLink.Group.Equals(base.Group, StringComparison.OrdinalIgnoreCase))
				{
					throw new PrivacyItemExistsException(StringResourceManager.GetString("Exception_mylinks_cs13"));
				}
			}
		}
		base.Commit();
	}

	private void SetContentClassIfDocument()
	{
		if (m_strContentClass.Length > 0)
		{
			return;
		}
		string url = base.Url;
		int num = url.LastIndexOf('.');
		if (num > 0)
		{
			string text = url.Substring(checked(num + 1));
			if (text.Equals("doc", StringComparison.OrdinalIgnoreCase) || text.Equals("rtf", StringComparison.OrdinalIgnoreCase) || text.Equals("xml", StringComparison.OrdinalIgnoreCase) || text.Equals("txt", StringComparison.OrdinalIgnoreCase) || text.Equals("dot", StringComparison.OrdinalIgnoreCase) || text.Equals("xls", StringComparison.OrdinalIgnoreCase) || text.Equals("csv", StringComparison.OrdinalIgnoreCase) || text.Equals("xlt", StringComparison.OrdinalIgnoreCase) || text.Equals("xlw", StringComparison.OrdinalIgnoreCase) || text.Equals("dbf", StringComparison.OrdinalIgnoreCase) || text.Equals("prn", StringComparison.OrdinalIgnoreCase) || text.Equals("ppt", StringComparison.OrdinalIgnoreCase) || text.Equals("mdb", StringComparison.OrdinalIgnoreCase) || text.Equals("mda", StringComparison.OrdinalIgnoreCase) || text.Equals("mde", StringComparison.OrdinalIgnoreCase) || text.Equals("ade", StringComparison.OrdinalIgnoreCase) || text.Equals("adp", StringComparison.OrdinalIgnoreCase))
			{
				m_strContentClass = "Document";
			}
		}
	}
}
