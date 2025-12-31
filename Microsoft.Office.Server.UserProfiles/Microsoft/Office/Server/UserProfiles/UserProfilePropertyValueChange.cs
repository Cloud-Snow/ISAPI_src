using System;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a change to the property value of a user profile.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class UserProfilePropertyValueChange : UserProfileChange
{
	private long m_propertyId;

	private Property m_property;

	private string m_newValueAccountName;

	private UserProfile m_NewValueProfile;

	private object m_newValue;

	private string m_SecondaryValue;

	/// <summary>Gets the user profile property.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.UserProfiles.Property" /> object.</returns>
	public Property ProfileProperty => m_property;

	/// <summary>Gets the user profile corresponding to the new value.</summary>
	/// <returns>The user profile corresponding to the new value.</returns>
	public UserProfile NewValueProfile
	{
		get
		{
			if (string.IsNullOrEmpty(m_newValueAccountName))
			{
				return null;
			}
			if (m_NewValueProfile == null)
			{
				UserProfileManager userProfileManager = ((!(base.ProfileManager is UserProfileManager)) ? new UserProfileManager(base.ProfileManager.UserProfileApplicationProxy, base.ProfileManager.PartitionID) : (base.ProfileManager as UserProfileManager));
				m_NewValueProfile = userProfileManager.GetUserProfile(m_newValueAccountName);
			}
			return m_NewValueProfile;
		}
	}

	/// <summary>Returns the taxonomy term object that represents the new value. Returns null if the new value is not a taxonomy term.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.Taxonomy.Term" />
	/// .</returns>
	public Term NewValueTerm
	{
		get
		{
			if (m_newValue == null || !ProfileProperty.IsTaxonomic)
			{
				return null;
			}
			TermStore defaultKeywordsTermStore = base.ProfileManager.UserProfileApplicationProxy.GetTaxonomySession(base.ProfileManager.PartitionID).DefaultKeywordsTermStore;
			if (defaultKeywordsTermStore == null)
			{
				return null;
			}
			try
			{
				TermSet termSet = ProfileProperty.SubtypeProperty.CoreProperty.TermSet;
				return (termSet == null) ? defaultKeywordsTermStore.GetTerm((Guid)m_newValue) : termSet.GetTerm((Guid)m_newValue);
			}
			catch (InvalidCastException ex)
			{
				ULS.SendTraceTag(1667921715u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Error getting value for taxonomic property: {0}, exception: {1}.", ProfileProperty.Name, ex);
				return null;
			}
		}
	}

	public string SecondaryValue => m_SecondaryValue;

	/// <returns>Returns 
	/// <see cref="T:System.Object" />
	/// .</returns>
	protected internal object NewValueInternal
	{
		get
		{
			return m_newValue;
		}
		set
		{
			m_newValue = value;
		}
	}

	internal UserProfilePropertyValueChange(ProfileManagerBase profileManager, SqlDataReader reader, bool loadProfile, ProfileBase profile)
		: base(profileManager, reader, loadProfile, profile)
	{
		m_propertyId = (long)reader["ChangedPropertyId"];
		if (base.ChangedProfile == null)
		{
			throw new UserNotFoundException("");
		}
		ProfileSubtype profileSubtype = base.ChangedProfile.ProfileSubtype;
		ProfileSubtypeProperty propertyById = profileSubtype.Properties.GetPropertyById(m_propertyId);
		if (propertyById == null)
		{
			throw new PropertyNotDefinedException(string.Empty);
		}
		m_property = new Property(propertyById);
		base.PrivacyPolicy = m_property;
		PropertyDataType propertyDataType = profileManager.PropertyDataTypes[m_property.Type];
		if (propertyDataType.IsPerson)
		{
			m_newValueAccountName = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(reader["NewValueData"]);
		}
		if (m_property.IsTaxonomic)
		{
			object obj = reader["SecondaryValue"];
			m_SecondaryValue = obj as string;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Object" />
	/// .</returns>
	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	protected internal object GetNewValue()
	{
		if (ProfileProperty.IsTaxonomic)
		{
			return NewValueTerm?.Name;
		}
		return NewValueInternal;
	}
}
