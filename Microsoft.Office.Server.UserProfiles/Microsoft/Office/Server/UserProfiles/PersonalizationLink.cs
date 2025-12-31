using System;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Provides methods and properties to add, delete, retrieve, set, change, and manage personalization links and represents a link to a Personalization Site that is displayed on the navigation bar of the user's My Site.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PersonalizationLink : PrivacyItem
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal override Type ValidGroupEnumType => typeof(Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType);

	/// <summary>Returns a Boolean value that specifies whether a personalization link URL can be edited.</summary>
	/// <returns>If a personalization link URL is editable, true; otherwise, false.</returns>
	public override bool IsUrlEditable => true;

	/// <summary>Returns a Boolean value that specifies whether a personalization link can be edited.</summary>
	/// <returns>If a personalization link is editable, true; otherwise, false.</returns>
	public override bool IsEditable => true;

	/// <summary>Returns a Boolean value that specifies whether a personalization link title can be edited.</summary>
	/// <returns>If a personalization link title is editable, true; otherwise, false.</returns>
	public override bool IsTitleEditable => true;

	internal override bool IsUrlRequired => true;

	internal override bool IsTitleRequired => true;

	/// <summary>Gets the privacy policy for a privacy item.</summary>
	/// <returns>The PrivacyPolicyItem object for a privacy item.</returns>
	public override PrivacyPolicyItem Policy => GetPrivacyPolicy(PrivacyPolicyIdConstants.MyPersonalizationLinksOnMySite);

	internal PersonalizationLink(UserProfile ownerProfile, string strTitle, Uri uri)
		: base(ownerProfile)
	{
		InitializeNewPrivacyItem(strTitle, uri.ToString(), Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType.General, string.Empty, Privacy.Public);
		Commit();
	}

	internal PersonalizationLink(UserProfile ownerProfile, SqlDataReader reader)
		: base(ownerProfile, reader)
	{
	}

	/// <summary>Sets the property values of a personalization link.</summary>
	/// <param name="dataReader">A SqlDataReader object that has columns that contain the properties of a personalization link.</param>
	protected override void SetPropertyValues(SqlDataReader dataReader)
	{
		m_strTitle = dataReader.GetString(5);
		m_strUrl = dataReader.GetString(6);
		base.SetPropertyValues(dataReader);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="cmd"></param>
	protected internal override void AddCustomCommitFields(SqlCommand cmd)
	{
		cmd.Parameters.Add("@PageURL", SqlDbType.NVarChar, 2048).Value = m_strUrl;
		cmd.Parameters.Add("@Title", SqlDbType.NVarChar, 500).Value = m_strTitle;
	}
}
