using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the definition for a user profile property.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class Property : IPrivacyPolicyItem
{
	internal enum DBAction
	{
		Insert,
		Update,
		Delete
	}

	public const string PROFILEURI_PREFIX = "urn:schemas-microsoft-com:sharepoint:portal:profile:";

	public const string URI_UserGuid = "urn:schemas-microsoft-com:sharepoint:portal:profile:UserProfile_GUID";

	public const string URI_SID = "urn:schemas-microsoft-com:sharepoint:portal:profile:SID";

	public const string URI_AccountName = "urn:schemas-microsoft-com:sharepoint:portal:profile:AccountName";

	public const string URI_ResourceSID = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-ResourceSID";

	public const string URI_ResourceAccountName = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-ResourceAccountName";

	public const string URI_ADGUID = "ADGuid";

	public const string URI_DistinguishedName = "DistinguishedName";

	public const string URI_SourceObjectDN = "SourceObjectDN";

	public const string URI_FirstName = "urn:schemas-microsoft-com:sharepoint:portal:profile:FirstName";

	public const string URI_LastName = "urn:schemas-microsoft-com:sharepoint:portal:profile:LastName";

	public const string URI_PreferredName = "urn:schemas-microsoft-com:sharepoint:portal:profile:PreferredName";

	public const string URI_UserName = "urn:schemas-microsoft-com:sharepoint:portal:profile:UserName";

	public const string URI_WorkPhone = "urn:schemas-microsoft-com:sharepoint:portal:profile:WorkPhone";

	public const string URI_WorkEmail = "urn:schemas-microsoft-com:sharepoint:portal:profile:WorkEmail";

	public const string URI_Office = "urn:schemas-microsoft-com:sharepoint:portal:profile:Office";

	public const string URI_WebSite = "urn:schemas-microsoft-com:sharepoint:portal:profile:WebSite";

	public const string URI_PersonalSpace = "urn:schemas-microsoft-com:sharepoint:portal:profile:PersonalSpace";

	public const string URI_PublicSiteRedirect = "urn:schemas-microsoft-com:sharepoint:portal:profile:PublicSiteRedirect";

	public const string URI_Title = "urn:schemas-microsoft-com:sharepoint:portal:profile:Title";

	public const string URI_JobTitle = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-JobTitle";

	public const string URI_Manager = "urn:schemas-microsoft-com:sharepoint:portal:profile:Manager";

	public const string URI_Department = "urn:schemas-microsoft-com:sharepoint:portal:profile:Department";

	public const string URI_SPSDepartment = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-Department";

	public const string URI_AboutMe = "urn:schemas-microsoft-com:sharepoint:portal:profile:AboutMe";

	public const string URI_Dottedline = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-Dotted-line";

	public const string URI_Peers = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-Peers";

	public const string URI_Responsibility = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-Responsibility";

	public const string URI_Skills = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-Skills";

	public const string URI_Interests = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-Interests";

	public const string URI_HashTags = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-HashTags";

	public const string URI_BlogWebId = "urn:schemas-microsoft-com:sharepoint:portal:profile:BlogWebId";

	public const string URI_Location = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-Location";

	public const string URI_TimeZone = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-TimeZone";

	public const string URI_EmailOptin = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-EmailOptin";

	public const string URI_StatusNotes = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-StatusNotes";

	public const string URI_PhoneticDisplayName = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-PhoneticDisplayName";

	public const string URI_PhoneticFirstName = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-PhoneticFirstName";

	public const string URI_PhoneticLastName = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-PhoneticLastName";

	public const string URI_DisplayOrder = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-DisplayOrder";

	public const string URI_PrivacyActivity = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-PrivacyActivity";

	public const string URI_PrivacyPeople = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-PrivacyPeople";

	public const string URI_PrivacyContent = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-PrivacyContent";

	public const string URI_FeedIdentifier = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-FeedIdentifier";

	public const string URI_PersonalSiteCapabilities = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-PersonalSiteCapabilities";

	public const string URI_FirstRunExperience = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-O15FirstRunExperience";

	public const string URI_PersonalSiteInstantiationState = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-PersonalSiteInstantiationState";

	public const string URI_PersonalSiteFirstCreationTime = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-PersonalSiteFirstCreationTime";

	public const string URI_PersonalSiteLastCreationTime = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-PersonalSiteLastCreationTime";

	public const string URI_PersonalSiteNumberOfRetries = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-PersonalSiteNumberOfRetries";

	public const string URI_PersonalSiteFirstCreationError = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-PersonalSiteFirstCreationError";

	public const string URI_OfficeGraphEnabled = "urn:schemas-microsoft-com:sharepoint:portal:profile:OfficeGraphEnabled";

	public const string URI_UserType = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-UserType";

	public const string URI_HideFromAddressLists = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-HideFromAddressLists";

	public const string URI_RecipientTypeDetails = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-RecipientTypeDetails";

	public const string URI_DelveFlags = "urn:schemas-microsoft-com:sharepoint:portal:profile:DelveFlags";

	public const string URI_PulseMRUPeople = "urn:schemas-microsoft-com:sharepoint:portal:profile:PulseMRUPeople";

	internal const string xmlROOT = "MSPROFILE";

	internal const string xmlELE_Profile = "PROFILE";

	internal const string xmlELE_Property = "PROPERTY";

	internal const string xmlELE_Vocabulary = "VOCABULARY";

	internal const string xmlELE_Vocabulary_Term = "TERM";

	internal const string xmlATR_ProfileName = "ProfileName";

	internal const string xmlATR_PropName = "PropertyName";

	internal const string xmlATR_UpdateFlag = "bUpdate";

	internal const string xmlATR_DisplayOrder = "DisplayOrder";

	internal const int MAXLength_Name = 50;

	internal const int MAXLength_DisplayName = 50;

	internal const int MAXLength_Description = 512;

	internal const int MAXLength_VocVal = 400;

	internal ProfileSubtypeProperty m_SubtypeProperty;

	[Obsolete]
	private ChoiceList m_ChoiceList;

	/// <summary>Gets or sets the property name that uniquely identifies this user profile property for this site and in the user profile database.</summary>
	/// <returns>The property name that uniquely identifies this user profile property for this site and in the user profile database. </returns>
	public string Name
	{
		get
		{
			return m_SubtypeProperty.Name;
		}
		set
		{
			m_SubtypeProperty.Name = value;
		}
	}

	public string ManagedPropertyName => m_SubtypeProperty.CoreProperty.ManagedPropertyName;

	/// <summary>Gets or sets the name of the property data type of the user profile property.</summary>
	/// <returns>The friendly name of the type of the user profile property.</returns>
	public string Type
	{
		get
		{
			return m_SubtypeProperty.CoreProperty.Type;
		}
		set
		{
			m_SubtypeProperty.CoreProperty.Type = value;
		}
	}

	[Obsolete("Use CoreProperty's TermSet to retrieve taxonomic information for this property.")]
	public ChoiceList ChoiceList
	{
		get
		{
			if (m_ChoiceList == null)
			{
				m_ChoiceList = new ChoiceList(this);
			}
			return m_ChoiceList;
		}
	}

	/// <summary>Gets or sets the display name of the user profile property.</summary>
	/// <returns>String that represents the display name of the user profile property.</returns>
	public string DisplayName
	{
		get
		{
			return m_SubtypeProperty.CoreProperty.DisplayName;
		}
		set
		{
			m_SubtypeProperty.CoreProperty.DisplayName = value;
		}
	}

	public LocalizedStringManager DisplayNameLocalized => m_SubtypeProperty.CoreProperty.DisplayNameLocalized;

	public string Description
	{
		get
		{
			return m_SubtypeProperty.CoreProperty.Description;
		}
		set
		{
			m_SubtypeProperty.CoreProperty.Description = value;
		}
	}

	public LocalizedStringManager DescriptionLocalized => m_SubtypeProperty.CoreProperty.DescriptionLocalized;

	public string URI => m_SubtypeProperty.CoreProperty.URI;

	/// <summary>Gets a value indicating whether this user profile property is a system-reserved property.</summary>
	/// <returns>true if this user profile property is a system-reserved property; otherwise, false.</returns>
	public bool IsSystem => m_SubtypeProperty.TypeProperty.IsSystem;

	public bool AllowPolicyOverride => m_SubtypeProperty.AllowPolicyOverride;

	/// <summary>Gets or sets a value indicating whether a user can edit this user profile property.</summary>
	/// <returns>true if a user can edit this user profile property; otherwise, false.</returns>
	public bool IsUserEditable
	{
		get
		{
			return m_SubtypeProperty.IsUserEditable;
		}
		set
		{
			m_SubtypeProperty.IsUserEditable = value;
		}
	}

	/// <summary>Gets a value indicating whether the administrator can edit this user profile property.</summary>
	/// <returns>true if the administrator can edit this user profile property; otherwise, false.</returns>
	public bool IsAdminEditable => m_SubtypeProperty.IsAdminEditable;

	/// <summary>Gets a value indicating whether this user profile property is mapped to an Active Directory directory service property.</summary>
	/// <returns>true if this user profile property is mapped to an Active Directory directory service property; otherwise, false.</returns>
	public bool IsImported => m_SubtypeProperty.IsImported;

	/// <summary>Gets or sets the maximum data length of the property of the user profile.</summary>
	/// <returns>The maximum data length of the return value of the user profile property according to the data type.</returns>
	public int Length
	{
		get
		{
			return m_SubtypeProperty.CoreProperty.Length;
		}
		set
		{
			m_SubtypeProperty.CoreProperty.Length = value;
		}
	}

	public bool IsMultivalued
	{
		get
		{
			return m_SubtypeProperty.CoreProperty.IsMultivalued;
		}
		set
		{
			m_SubtypeProperty.CoreProperty.IsMultivalued = value;
		}
	}

	[Obsolete("Use CoreProperty's TermSet to retrieve taxonomic information for this property.")]
	public ChoiceTypes ChoiceType
	{
		get
		{
			TermSet termSet = m_SubtypeProperty.CoreProperty.TermSet;
			if (termSet != null)
			{
				if (!termSet.IsOpenForTermCreation)
				{
					return ChoiceTypes.Closed;
				}
				return ChoiceTypes.Open;
			}
			return ChoiceTypes.Off;
		}
		set
		{
			TermSet termSet = m_SubtypeProperty.CoreProperty.TermSet;
			if (termSet == null && value != ChoiceTypes.Off)
			{
				try
				{
					termSet = m_SubtypeProperty.UserProfileApplicationProxy.GetDefaultTaxonomyGroupForProfileProperties(m_SubtypeProperty.PartitionID).TermSets[Name];
				}
				catch (ArgumentOutOfRangeException)
				{
					termSet = null;
				}
				if (termSet == null)
				{
					TermStore termStore = m_SubtypeProperty.UserProfileApplicationProxy.GetDefaultTaxonomyGroupForProfileProperties(m_SubtypeProperty.PartitionID).TermStore;
					Group obj = termStore.GetGroup(m_SubtypeProperty.UserProfileApplicationProxy.GetDefaultTaxonomyGroupForProfileProperties(m_SubtypeProperty.PartitionID).Id);
					termSet = obj.CreateTermSet(Name);
					termStore.CommitAll();
				}
				if (termSet != null)
				{
					m_SubtypeProperty.CoreProperty.TermSetId = termSet.Id;
				}
			}
			if (termSet != null)
			{
				switch (value)
				{
				case ChoiceTypes.Closed:
					termSet.IsOpenForTermCreation = false;
					break;
				case ChoiceTypes.Open:
					termSet.IsOpenForTermCreation = true;
					break;
				}
				termSet.TermStore.CommitAll();
			}
		}
	}

	[Obsolete("Use DefaultPrivacy and UserOverridePrivacy properties to set privacy settings")]
	internal bool IsPrivate
	{
		get
		{
			return m_SubtypeProperty.IsPrivate;
		}
		set
		{
			m_SubtypeProperty.IsPrivate = value;
		}
	}

	public Privacy DefaultPrivacy
	{
		get
		{
			return m_SubtypeProperty.DefaultPrivacy;
		}
		set
		{
			m_SubtypeProperty.DefaultPrivacy = value;
		}
	}

	public bool UserOverridePrivacy
	{
		get
		{
			return m_SubtypeProperty.UserOverridePrivacy;
		}
		set
		{
			m_SubtypeProperty.UserOverridePrivacy = value;
		}
	}

	public bool IsReplicable
	{
		get
		{
			return m_SubtypeProperty.TypeProperty.IsReplicable;
		}
		set
		{
			m_SubtypeProperty.TypeProperty.IsReplicable = value;
		}
	}

	public PrivacyPolicy PrivacyPolicy
	{
		get
		{
			return m_SubtypeProperty.PrivacyPolicy;
		}
		set
		{
			m_SubtypeProperty.PrivacyPolicy = value;
		}
	}

	internal bool IsExpanded => m_SubtypeProperty.CoreProperty.IsExpanded;

	/// <summary>Gets the order in which user profile properties are displayed.</summary>
	/// <returns>The integer that represents the order in which user profile properties are displayed. </returns>
	public int DisplayOrder => m_SubtypeProperty.DisplayOrder;

	public bool IsColleagueEventLog
	{
		get
		{
			return m_SubtypeProperty.TypeProperty.IsEventLog;
		}
		set
		{
			m_SubtypeProperty.TypeProperty.IsEventLog = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether this user profile property serves as the alias of the user.</summary>
	/// <returns>true if this user profile property is related to the user's name and account in portal operations and search results; otherwise, false.</returns>
	public bool IsAlias
	{
		get
		{
			return m_SubtypeProperty.IsAlias;
		}
		set
		{
			m_SubtypeProperty.CoreProperty.IsAlias = value;
		}
	}

	public bool IsSearchable
	{
		get
		{
			return m_SubtypeProperty.CoreProperty.IsSearchable;
		}
		set
		{
			m_SubtypeProperty.CoreProperty.IsSearchable = value;
		}
	}

	public bool IsUpgrade
	{
		get
		{
			return m_SubtypeProperty.IsUpgrade;
		}
		set
		{
			m_SubtypeProperty.IsUpgrade = value;
		}
	}

	public bool IsUpgradePrivate
	{
		get
		{
			return m_SubtypeProperty.IsUpgradePrivate;
		}
		set
		{
			m_SubtypeProperty.IsUpgradePrivate = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether this user profile property is visible on the Edit My Profile page.</summary>
	/// <returns>true if this user profile property is visible on the Edit My Profile page; otherwise, false.</returns>
	public bool IsVisibleOnEditor
	{
		get
		{
			return m_SubtypeProperty.TypeProperty.IsVisibleOnEditor;
		}
		set
		{
			m_SubtypeProperty.TypeProperty.IsVisibleOnEditor = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether this user profile property is displayed in the Details section of the user profile in the public view of each user's personal site.</summary>
	/// <returns>true if this user profile property is displayed in the Details section of the user profile in the public view of each user's personal site; otherwise, false.</returns>
	public bool IsVisibleOnViewer
	{
		get
		{
			return m_SubtypeProperty.TypeProperty.IsVisibleOnViewer;
		}
		set
		{
			m_SubtypeProperty.TypeProperty.IsVisibleOnViewer = value;
		}
	}

	public bool IsTaxonomic => m_SubtypeProperty.CoreProperty.IsTaxonomic;

	public MultiValueSeparator Separator
	{
		get
		{
			return m_SubtypeProperty.CoreProperty.Separator;
		}
		set
		{
			m_SubtypeProperty.CoreProperty.Separator = value;
		}
	}

	public int MaximumShown
	{
		get
		{
			return m_SubtypeProperty.TypeProperty.MaximumShown;
		}
		set
		{
			m_SubtypeProperty.TypeProperty.MaximumShown = value;
		}
	}

	/// <summary>Gets a value indicating whether this property is a section.</summary>
	/// <returns>true if this property is a section; otherwise, false.</returns>
	public bool IsSection => m_SubtypeProperty.IsSection;

	public bool IsRequired => m_SubtypeProperty.IsRequired;

	public string SubtypeName => m_SubtypeProperty.ProfileName;

	internal bool IsAvailableByWebService => m_SubtypeProperty.CoreProperty.IsAvailableByWebService;

	internal int DefaultLanguage => m_SubtypeProperty.CoreProperty.DefaultLanguage;

	internal PropertyDataTypeCollection DataTypes => m_SubtypeProperty.CoreProperty.DataTypes;

	internal bool IsAuxiliary => m_SubtypeProperty.CoreProperty.IsAuxiliary;

	public ProfileSubtypeProperty SubtypeProperty => m_SubtypeProperty;

	internal Property(SPServiceContext serviceContext, string strPropURI, string strPropName, string strSectionName)
	{
		ProfileSubtypePropertyManager profileSubtypeProperties = ProfilePropertyManager.Get(serviceContext).GetProfileSubtypeProperties("UserProfile");
		if (strSectionName != null)
		{
			m_SubtypeProperty = profileSubtypeProperties.GetSectionByName(strSectionName.Trim());
			return;
		}
		if (strPropURI != null)
		{
			m_SubtypeProperty = profileSubtypeProperties.GetPropertyByURI(strPropURI.Trim());
			return;
		}
		if (strPropName != null)
		{
			m_SubtypeProperty = profileSubtypeProperties.GetPropertyByName(strPropName.Trim());
			return;
		}
		throw new PropertyNotDefinedException(StringResourceManager.GetString("Exception_Property_cs0"));
	}

	internal Property(SPServiceContext serviceContext, long propertyId)
	{
		ProfileSubtypePropertyManager profileSubtypeProperties = ProfilePropertyManager.Get(serviceContext).GetProfileSubtypeProperties("UserProfile");
		m_SubtypeProperty = profileSubtypeProperties.GetPropertyById(propertyId);
	}

	internal Property(SPServiceContext serviceContext, bool fIsSection)
	{
		ProfilePropertyManager profilePropertyManager = ProfilePropertyManager.Get(serviceContext);
		CoreProperty coreProperty = profilePropertyManager.GetCoreProperties().Create(fIsSection);
		ProfileTypeProperty typeProperty = profilePropertyManager.GetProfileTypeProperties(ProfileType.User).Create(coreProperty);
		m_SubtypeProperty = profilePropertyManager.GetProfileSubtypeProperties("UserProfile").Create(typeProperty);
	}

	internal Property(ProfileSubtypeProperty subtypeProperty)
	{
		m_SubtypeProperty = subtypeProperty;
	}

	/// <summary>Commits changes made to a property to the user profile database.</summary>
	public void Commit()
	{
		m_SubtypeProperty.CoreProperty.Commit();
		m_SubtypeProperty.TypeProperty.Commit();
		m_SubtypeProperty.Commit();
	}

	public SPField GetUserInfoListField(SPSite site)
	{
		return m_SubtypeProperty.CoreProperty.GetUserInfoListField(site);
	}

	internal static char[] GetInputSeparators(MultiValueSeparator separator)
	{
		return CoreProperty.GetInputSeparators(separator);
	}

	internal static string GetOutputSeparator(MultiValueSeparator separator)
	{
		return CoreProperty.GetOutputSeparator(separator, isPlainText: false);
	}

	internal static string GetOutputSeparator(MultiValueSeparator separator, bool bPlainText)
	{
		return CoreProperty.GetOutputSeparator(separator, bPlainText);
	}
}
