using System;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using System.Xml;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the definition for the most fundamental elements of a profile property. Different profile types can share the same core properties.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class CoreProperty : PropertyBase
{
	public const string PROFILEURI_PREFIX = "urn:schemas-microsoft-com:sharepoint:portal:profile:";

	public const string URI_UserGuid = "urn:schemas-microsoft-com:sharepoint:portal:profile:UserProfile_GUID";

	public const string URI_SID = "urn:schemas-microsoft-com:sharepoint:portal:profile:SID";

	public const string URI_AccountName = "urn:schemas-microsoft-com:sharepoint:portal:profile:AccountName";

	public const string URI_ResourceSID = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-ResourceSID";

	public const string URI_ResourceAccountName = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-ResourceAccountName";

	public const string URI_ADGUID = "ADGuid";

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

	public const string URI_PrivacyActivity = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-PrivacyActivity";

	public const string URI_PrivacyPeople = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-PrivacyPeople";

	public const string URI_FeedIdentifier = "urn:schemas-microsoft-com:sharepoint:portal:profile:SPS-FeedIdentifier";

	internal const string xmlELE_Vocabulary = "VOCABULARY";

	internal const string xmlELE_Vocabulary_Term = "TERM";

	internal const int MAXLength_Name = 50;

	internal const int MAXLength_DisplayName = 75;

	internal const int MAXLength_Description = 256;

	internal const int MAXLength_VocVal = 400;

	private long m_PropertyID;

	private string m_URI;

	private string m_Name;

	private bool m_IsSection;

	private bool m_IsExpanded;

	internal string m_OldName;

	private string m_DataType;

	private int m_Length;

	private bool m_IsAlias;

	private bool m_IsAuxiliary;

	private bool m_IsMultivalued;

	private bool m_IsSearchable;

	private bool m_DonotUseTaxonomy;

	private MultiValueSeparator m_Separator;

	private Guid? m_termSetId;

	private LocalizedStringManager m_DisplayNames;

	private LocalizedStringManager m_Descriptions;

	/// <summary>Gets or sets the name that uniquely identifies this profile core property for this site and in the user profile database.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public override string Name
	{
		get
		{
			return m_Name;
		}
		set
		{
			AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
			if (!m_IsSection && !base.IsNewProperty)
			{
				throw new UpdateReadOnlyFieldException(StringResourceManager.GetString("Exception_Property_cs1"));
			}
			m_Name = Microsoft.Office.Server.UserProfiles.Validation.SqlStringValidate("Name", value, 50, fTrimRequired: true, fAllowEmpty: false, !m_IsSection);
			if (m_Name.StartsWith("SPS-", StringComparison.OrdinalIgnoreCase))
			{
				throw new InvalidValueException(StringResourceManager.GetString("Exception_Property_Name_SPSReservedPrefix"));
			}
			if (base.IsNewProperty)
			{
				m_OldName = m_Name;
			}
			m_IsChanged = true;
		}
	}

	/// <summary>Retrieves the managed property name for the profile core property that is used for search queries.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string ManagedPropertyName => GetManagedPropertyMapping(m_Name);

	/// <summary>Retrieves a list of localized user-facing display names for the profile core property.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.UserProfiles.LocalizedStringManager" />
	/// .</returns>
	public LocalizedStringManager DisplayNameLocalized
	{
		get
		{
			if (m_DisplayNames == null)
			{
				m_DisplayNames = new LocalizedStringManager(this, 75);
			}
			return m_DisplayNames;
		}
	}

	/// <summary>Gets or sets the localized display name of the profile core property.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string DisplayName
	{
		get
		{
			string text = null;
			if (Thread.CurrentThread.CurrentUICulture != null)
			{
				text = DisplayNameLocalized[Thread.CurrentThread.CurrentUICulture.LCID];
			}
			if (string.IsNullOrEmpty(text))
			{
				text = DisplayNameLocalized[DefaultLanguage];
			}
			if (string.IsNullOrEmpty(text))
			{
				if (!base.IsNewProperty)
				{
					ULS.SendTraceTag(830025835u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Property had no display name: {0}.", m_Name);
				}
				text = Name;
			}
			return text;
		}
		set
		{
			if (Thread.CurrentThread.CurrentUICulture != null)
			{
				DisplayNameLocalized[Thread.CurrentThread.CurrentUICulture.LCID] = value;
			}
			if (Thread.CurrentThread.CurrentUICulture == null || string.IsNullOrEmpty(DisplayNameLocalized[DefaultLanguage]))
			{
				DisplayNameLocalized[DefaultLanguage] = value;
			}
		}
	}

	/// <summary>Retrieves a list of the localized user-facing descriptions for the profile core property.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.UserProfiles.LocalizedStringManager" />
	/// .</returns>
	public LocalizedStringManager DescriptionLocalized
	{
		get
		{
			if (m_Descriptions == null)
			{
				m_Descriptions = new LocalizedStringManager(this, 256);
			}
			return m_Descriptions;
		}
	}

	/// <summary>Gets or sets the user-facing localized description of the profile core property.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string Description
	{
		get
		{
			string text = null;
			if (Thread.CurrentThread.CurrentUICulture != null)
			{
				text = DescriptionLocalized[Thread.CurrentThread.CurrentUICulture.LCID];
			}
			if (string.IsNullOrEmpty(text))
			{
				text = DescriptionLocalized[DefaultLanguage];
			}
			return text;
		}
		set
		{
			DescriptionLocalized[DefaultLanguage] = value;
		}
	}

	/// <summary>Gets a value indicating whether this property is a section.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public override bool IsSection => m_IsSection;

	/// <summary>Gets or sets the name of the data type of the profile core property.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string Type
	{
		get
		{
			if (!IsSection)
			{
				return m_DataType;
			}
			return "section";
		}
		set
		{
			AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
			ExclusiveCheck(m_IsSection, "Data Type");
			if (!base.IsNewProperty)
			{
				throw new UpdateReadOnlyFieldException(StringResourceManager.GetString("Exception_Property_cs2"));
			}
			string text = value;
			PropertyDataType propertyDataType = DataTypes[text];
			if (propertyDataType == null || propertyDataType.Name == null)
			{
				if (StringSupport.StringCompareInvariantCulture("string", text, ignoreCase: true) != 0)
				{
					throw new InvalidDataTypeException(StringResourceManager.GetString("Exception_Property_cs17"));
				}
				text = ((!m_IsMultivalued) ? "string (Single Value)" : "string (Multi Value)");
			}
			m_DataType = text;
			m_IsChanged = true;
		}
	}

	/// <summary>Gets or sets the maximum data length of the profile core property.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Int32" />
	/// .</returns>
	public int Length
	{
		get
		{
			return m_Length;
		}
		set
		{
			AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
			ExclusiveCheck(m_IsSection, "Length");
			if (!base.IsNewProperty)
			{
				throw new UpdateReadOnlyFieldException(StringResourceManager.GetString("Exception_Property_cs3"));
			}
			if (IsTaxonomic)
			{
				ULS.SendTraceTag(1664251751u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Setting length for taxonomic property is unnecessary.");
			}
			m_Length = value;
			m_IsChanged = true;
		}
	}

	/// <summary>Gets or sets a value indicating whether the profile core property can have multiple values.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public bool IsMultivalued
	{
		get
		{
			return m_IsMultivalued;
		}
		set
		{
			AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
			ExclusiveCheck(m_IsSection, "IsMultivalued");
			if (!base.IsNewProperty)
			{
				throw new UpdateReadOnlyFieldException(StringResourceManager.GetString("Exception_Property_cs4"));
			}
			if (m_IsMultivalued != value)
			{
				if (value && StringSupport.StringCompareInvariantCulture(m_DataType, "string (Single Value)", ignoreCase: true) == 0)
				{
					m_DataType = "string (Multi Value)";
				}
				else if (!value && StringSupport.StringCompareInvariantCulture(m_DataType, "string (Multi Value)", ignoreCase: true) == 0)
				{
					m_DataType = "string (Single Value)";
				}
			}
			m_IsMultivalued = value;
			m_IsChanged = true;
		}
	}

	/// <summary>Gets or sets a value indicating whether this profile core property serves as the alias of the user.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public bool IsAlias
	{
		get
		{
			return m_IsAlias;
		}
		set
		{
			AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
			ExclusiveCheck(m_IsSection, "IsAlias");
			m_IsAlias = value;
			m_IsChanged = true;
		}
	}

	/// <summary>Gets or sets a value indicating whether values of this profile core property are indexed by search.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public bool IsSearchable
	{
		get
		{
			return m_IsSearchable;
		}
		set
		{
			AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
			ExclusiveCheck(m_IsSection, "IsSearchable");
			m_IsSearchable = value;
			m_IsChanged = true;
		}
	}

	/// <summary>Gets or sets the value of the separator used by the user interface for user profile core properties that have multiple values.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.UserProfiles.MultiValueSeparator" />
	/// .</returns>
	public MultiValueSeparator Separator
	{
		get
		{
			return m_Separator;
		}
		set
		{
			AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
			ExclusiveCheck(m_IsSection, "Separator");
			m_Separator = value;
			m_IsChanged = true;
		}
	}

	/// <summary>Gets the number of times this property is used in the user profiles database.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Int32" />
	/// .</returns>
	public int UseCount
	{
		get
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_partitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_GetProfileCountWithProperty");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_partitionID;
			sqlCommand.Parameters.Add("@PropertyName", SqlDbType.NVarChar, 50).Value = Name;
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@NoOfProfiles", SqlDbType.Int);
			sqlParameter.Direction = ParameterDirection.Output;
			SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@Error", SqlDbType.Int);
			sqlParameter2.Direction = ParameterDirection.Output;
			int num = 0;
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
				if ((int)sqlParameter2.Value != 0)
				{
					throw new PropertyNotDefinedException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileConfigManager_cs0"), new object[1] { Name }));
				}
				return (int)sqlParameter.Value;
			}
			catch (SqlException ex)
			{
				ULS.SendExceptionTag(963719524u, ULSCat.msoulscat_SPS_UserProfiles, ex);
				throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileConfigManager_cs1"));
			}
		}
	}

	/// <summary>Gets or sets the <see cref="T:Microsoft.Sharepoint.Taxonomy.TermSet" /> for this profile core property. This is the term set from which taxonomic terms are retrieved and to which they are stored. The keywords term set is used by default when no term set has been specified.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.Taxonomy.TermSet" />
	/// .</returns>
	public TermSet TermSet
	{
		get
		{
			if (!IsTaxonomic)
			{
				return null;
			}
			TaxonomySession taxonomySession = base.UserProfileApplicationProxy.GetTaxonomySession(base.PartitionID);
			if (taxonomySession == null || taxonomySession.DefaultKeywordsTermStore == null)
			{
				return null;
			}
			if (!m_termSetId.HasValue || m_termSetId == Guid.Empty)
			{
				return taxonomySession.DefaultKeywordsTermStore.KeywordsTermSet;
			}
			TermSet termSet = taxonomySession.DefaultKeywordsTermStore.GetTermSet(m_termSetId.Value);
			if (termSet != null)
			{
				return termSet;
			}
			return taxonomySession.DefaultKeywordsTermStore.KeywordsTermSet;
		}
		set
		{
			if (value == null)
			{
				TermSetId = null;
			}
			else
			{
				TermSetId = value.Id;
			}
			m_IsChanged = true;
		}
	}

	internal override string URI => m_URI;

	internal override long PropertyID => m_PropertyID;

	internal bool IsExpanded => m_IsExpanded;

	internal int DefaultLanguage => m_UserProfileApplicationProxy.InstalledDefaultLanguage;

	internal bool IsAuxiliary => m_IsAuxiliary;

	internal bool IsAvailableByWebService
	{
		get
		{
			if (!IsSection && Name != "ADGuid")
			{
				return !Type.Equals("binary", StringComparison.OrdinalIgnoreCase);
			}
			return false;
		}
	}

	internal PropertyDataTypeCollection DataTypes => PropertyDataTypeCollection.Get(m_UserProfileApplicationProxy, m_partitionID);

	internal bool IsTaxonomic
	{
		get
		{
			if (!m_DonotUseTaxonomy)
			{
				if (!TermSetId.HasValue)
				{
					if (IsMultivalued)
					{
						return !DataTypes[Type].IsPerson;
					}
					return false;
				}
				return true;
			}
			return false;
		}
	}

	internal Guid? TermSetId
	{
		get
		{
			return m_termSetId;
		}
		set
		{
			if (IsTaxonomic || (base.IsNewProperty && (DataTypes[Type].AllowTaxonomic || (DataTypes[Type].AllowMultiValue && !DataTypes[Type].IsPerson))))
			{
				if (!value.HasValue && (!IsMultivalued || DataTypes[Type].IsPerson))
				{
					throw new UserProfileException(StringResourceManager.GetString("Exception_Property_cs39"));
				}
				m_termSetId = value;
				m_IsChanged = true;
				return;
			}
			throw new UserProfileException(StringResourceManager.GetString("Exception_Property_cs29"));
		}
	}

	internal CoreProperty(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, Microsoft.Office.Server.UserProfiles.GroupPropertyId groupPropertyId)
		: base(userProfileApplicationProxy, partitionID)
	{
		m_PropertyID = MemberGroup.groupPropertyDefinitions[(int)groupPropertyId].propertyId;
		m_Name = MemberGroup.groupPropertyDefinitions[(int)groupPropertyId].propertyName;
		m_IsSection = MemberGroup.groupPropertyDefinitions[(int)groupPropertyId].isSection;
		m_URI = MemberGroup.groupPropertyDefinitions[(int)groupPropertyId].uri;
		m_DataType = MemberGroup.groupPropertyDefinitions[(int)groupPropertyId].dataType;
		m_IsMultivalued = MemberGroup.groupPropertyDefinitions[(int)groupPropertyId].isMultiValued;
		m_IsAuxiliary = MemberGroup.groupPropertyDefinitions[(int)groupPropertyId].isAuxiliary;
		m_IsUpgrade = MemberGroup.groupPropertyDefinitions[(int)groupPropertyId].isUpgrade;
		m_IsUpgradePrivate = MemberGroup.groupPropertyDefinitions[(int)groupPropertyId].isUpgradePrivate;
		m_IsAlias = MemberGroup.groupPropertyDefinitions[(int)groupPropertyId].isAlias;
		m_IsSearchable = MemberGroup.groupPropertyDefinitions[(int)groupPropertyId].isSearchable;
		m_termSetId = MemberGroup.groupPropertyDefinitions[(int)groupPropertyId].termSetId;
		m_DonotUseTaxonomy = MemberGroup.groupPropertyDefinitions[(int)groupPropertyId].donotUseTaxonomy;
	}

	internal CoreProperty(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, bool isSection)
		: base(userProfileApplicationProxy, partitionID)
	{
		m_Name = string.Empty;
		m_URI = string.Empty;
		m_IsSection = isSection;
		m_IsSearchable = true;
		m_Separator = MultiValueSeparator.Comma;
	}

	internal CoreProperty(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, string propertyURI)
		: base(userProfileApplicationProxy, partitionID)
	{
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_GetCorePropertyInfo");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@PropertyURI", SqlDbType.NVarChar, 250);
			sqlParameter.Value = propertyURI;
			LoadPropertyDefinition(profileDatabaseSqlSession, sqlCommand, isSection: false);
		}
		base.IsNewProperty = false;
	}

	internal CoreProperty(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, string name, bool isSection)
		: base(userProfileApplicationProxy, partitionID)
	{
		m_Name = name;
		m_IsSection = isSection;
		LoadPropertyDefinition();
		base.IsNewProperty = false;
	}

	internal CoreProperty(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, IDataRecord record)
		: base(userProfileApplicationProxy, partitionID, record)
	{
		LoadPropertyDefinition(record);
	}

	/// <summary>Retrieves the SPField that correlates with this profile core property in the user information list from the specified SPSite.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.SPField" />
	/// .</returns>
	/// <param name="site"></param>
	public SPField GetUserInfoListField(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (site.RootWeb == null || site.RootWeb.SiteUserInfoList == null)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_Property_GetUserInfoListField_BadSite"));
		}
		return Microsoft.Office.Server.UserProfiles.UserSynchronizer.GetFieldFromUserInfoList(site.RootWeb.SiteUserInfoList, Name);
	}

	/// <summary>Commits changes made to a profile core property in the user profile database.</summary>
	public override void Commit()
	{
		Commit(forceChange: false);
	}

	protected override void AddToCollection()
	{
		base.ProfilePropertyManager.GetCoreProperties().AddToCollections(this);
	}

	internal static string GetOutputSeparator(MultiValueSeparator separator)
	{
		return GetOutputSeparator(separator, isPlainText: false);
	}

	internal static string GetOutputSeparator(MultiValueSeparator separator, bool isPlainText)
	{
		switch (separator)
		{
		case MultiValueSeparator.Semicolon:
			return StringResourceManager.GetString("PropertyOutputSeparator_Semicolon");
		case MultiValueSeparator.Newline:
			if (!isPlainText)
			{
				return "<br>";
			}
			return "\n\r";
		default:
			return StringResourceManager.GetString("PropertyOutputSeparator_Comma");
		}
	}

	internal static char[] GetInputSeparators(MultiValueSeparator separator)
	{
		return separator switch
		{
			MultiValueSeparator.Semicolon => StringResourceManager.GetString("PropertyInputSeparator_Semicolons").ToCharArray(), 
			MultiValueSeparator.Newline => new char[1] { '\n' }, 
			_ => StringResourceManager.GetString("PropertyInputSeparator_Commas").ToCharArray(), 
		};
	}

	internal override void InitializeLocalizedText(SqlDataReader dr)
	{
		int lcid = (int)dr["Lcid"];
		string text = (string)dr["Text"];
		int num = (int)dr["PropertyField"];
		if (!string.IsNullOrEmpty(text))
		{
			switch (num)
			{
			case 1:
				DisplayNameLocalized.AddInternal(lcid, text);
				break;
			case 2:
				DescriptionLocalized.AddInternal(lcid, text);
				break;
			default:
				ULS.SendTraceTag(830025836u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "CoreProperty: unrecognized localized string field type: {0}.", num.ToString(CultureInfo.InvariantCulture));
				break;
			}
		}
	}

	internal override void ActionValidate(DBAction action)
	{
		switch (action)
		{
		case DBAction.Insert:
			m_Name = Microsoft.Office.Server.UserProfiles.Validation.SqlStringValidate("Name", m_Name, 50, fTrimRequired: true, fAllowEmpty: false, fIsURI: true);
			ValidateDisplayNames();
			break;
		case DBAction.Update:
			ValidateDisplayNames();
			break;
		default:
			throw new InvalidOperationException(StringResourceManager.GetString("Exception_Property_cs37"));
		case DBAction.Delete:
			break;
		}
	}

	internal override void TypeValidate(DBAction action)
	{
		if (m_IsSection || action == DBAction.Delete)
		{
			return;
		}
		try
		{
			PropertyDataType propertyDataType = ValidateType();
			if (DataTypes[Type].IsEmail || DataTypes[Type].IsPerson || DataTypes[Type].IsURL || IsTaxonomic)
			{
				m_Length = DataTypes[Type].MaxCharCount;
			}
			else if (DataTypes[Type].MaxCharCount > 0)
			{
				if (m_Length > DataTypes[Type].MaxCharCount || m_Length < 1)
				{
					throw new InvalidValueException(StringResourceManager.GetString("Exception_Property_cs38"));
				}
			}
			else if (m_Length != 0)
			{
				throw new InvalidValueException(StringResourceManager.GetString("Exception_Property_cs18"));
			}
			if (m_IsMultivalued && !propertyDataType.AllowMultiValue)
			{
				throw new UpdateReadOnlyFieldException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("Exception_Property_cs19"), new object[1] { m_DataType }));
			}
		}
		catch (ArgumentNullException e)
		{
			throw new InvalidDataTypeException(StringResourceManager.GetString("Exception_Property_cs22"), e);
		}
		catch (Exception)
		{
			throw;
		}
	}

	internal PropertyDataType ValidateType()
	{
		PropertyDataType propertyDataType = DataTypes[m_DataType];
		if (propertyDataType == null || propertyDataType.Name == null)
		{
			throw new InvalidDataTypeException(StringResourceManager.GetString("Exception_Property_cs17"));
		}
		return propertyDataType;
	}

	internal void ValidateDisplayNames()
	{
		if (m_DisplayNames == null || m_DisplayNames.Count == 0 || !m_DisplayNames.ContainsKey(DefaultLanguage))
		{
			throw new InvalidValueException(StringResourceManager.GetString("Exception_Property_cs14"));
		}
		if (!IsTaxonomic || !IsMultivalued)
		{
			return;
		}
		char[] anyOf = new char[2] { '|', ';' };
		int[] uniqueLcids = DisplayNameLocalized.GetUniqueLcids();
		for (int i = 0; i < uniqueLcids.Length; i = checked(i + 1))
		{
			string text = DisplayNameLocalized[uniqueLcids[i]];
			if (!string.IsNullOrEmpty(text) && text.IndexOfAny(anyOf) >= 0)
			{
				throw new InvalidValueException(StringResourceManager.GetString("Exception_Property_cs40"));
			}
		}
	}

	private string GetManagedPropertyMapping(string propertyName)
	{
		if (null == base.UserProfileApplicationProxy)
		{
			return null;
		}
		return base.UserProfileApplicationProxy.GetManagedPropertyMapping(base.PartitionID, propertyName);
	}

	protected override void LoadPropertyDefinition()
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetCorePropertyInfo");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@PropertyName", SqlDbType.NVarChar, 50);
		sqlParameter.Value = m_Name;
		LoadPropertyDefinition(profileDatabaseSqlSession, sqlCommand, m_IsSection);
	}

	protected override void LoadPropertyDefinition(IDataRecord record)
	{
		m_PropertyID = (long)record["PropertyID"];
		m_Name = (string)record["PropertyName"];
		m_IsSection = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeBool(record["IsSection"]);
		object obj = record["Separator"];
		m_Separator = (MultiValueSeparator)(Convert.IsDBNull(obj) ? byte.MaxValue : ((byte)obj));
		obj = record["Length"];
		m_Length = ((!Convert.IsDBNull(obj)) ? ((int)obj) : 0);
		if (m_IsSection)
		{
			m_URI = null;
			m_IsExpanded = (bool)record["IsExpand"];
			m_OldName = m_Name;
			m_DataType = null;
			return;
		}
		m_URI = (string)record["PropertyURI"];
		m_DataType = (string)record["Name"];
		m_IsMultivalued = (bool)record["IsMultiValue"];
		m_IsAuxiliary = (bool)record["IsAuxiliary"];
		m_IsUpgrade = (bool)record["IsUpgrade"];
		m_IsUpgradePrivate = (bool)record["IsUpgradePrivate"];
		m_IsAlias = (bool)record["IsAlias"];
		m_IsSearchable = (bool)record["IsSearchable"];
		if (!Convert.IsDBNull(record["TermSetID"]))
		{
			m_termSetId = (Guid)record["TermSetID"];
		}
	}

	protected override void WriteRemovePropertyAttributesXML(XmlTextWriter xmlDoc)
	{
		xmlDoc.WriteAttributeString("PropertyType", "1");
	}

	protected override void WriteUpdatePropertyAttributesXML(XmlTextWriter xmlDoc, DBAction action)
	{
		xmlDoc.WriteAttributeString("PropertyType", "1");
		if (action == DBAction.Insert)
		{
			PropertyDataType propertyDataType = DataTypes[IsSection ? "boolean" : Type];
			xmlDoc.WriteAttributeString("DataTypeID", propertyDataType.TypeID.ToString(CultureInfo.InvariantCulture));
			if (propertyDataType.MaxCharCount > 0 && m_Length > 0)
			{
				xmlDoc.WriteAttributeString("Length", m_Length.ToString(NumberFormatInfo.InvariantInfo));
			}
		}
		xmlDoc.WriteAttributeString("IsAlias", m_IsAlias ? "1" : "0");
		xmlDoc.WriteAttributeString("IsExpand", m_IsExpanded ? "1" : "0");
		xmlDoc.WriteAttributeString("IsMultiValue", m_IsMultivalued ? "1" : "0");
		xmlDoc.WriteAttributeString("IsSearchable", m_IsSearchable ? "1" : "0");
		xmlDoc.WriteAttributeString("IsSection", m_IsSection ? "1" : "0");
		xmlDoc.WriteAttributeString("IsUpgrade", IsUpgrade ? "1" : "0");
		xmlDoc.WriteAttributeString("IsUpgradePrivate", IsUpgradePrivate ? "1" : "0");
		if (m_termSetId.HasValue)
		{
			xmlDoc.WriteAttributeString("TermSetID", m_termSetId.ToString());
		}
		int separator = (int)m_Separator;
		xmlDoc.WriteAttributeString("Separator", separator.ToString(NumberFormatInfo.InvariantInfo));
	}

	protected override void UpdateLocalizedData()
	{
		if (!DisplayNameLocalized.ContainsKey(DefaultLanguage))
		{
			throw new InvalidValueException(StringResourceManager.GetString("Exception_Property_cs6"));
		}
		if (!DisplayNameLocalized.IsChanged && !DescriptionLocalized.IsChanged)
		{
			return;
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_UpdatePropertyLoc");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@PropertyName", SqlDbType.NVarChar, 50).Value = Name;
		sqlCommand.Parameters.Add("@DisplayNamesXml", SqlDbType.Xml).Value = DisplayNameLocalized.SerializeLocalizedStrings();
		sqlCommand.Parameters.Add("@DescriptionsXml", SqlDbType.Xml).Value = DescriptionLocalized.SerializeLocalizedStrings();
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.ReturnValue;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			int num = (int)sqlParameter.Value;
			if (num != 0)
			{
				ULS.SendTraceTag(830025839u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "CoreProperty::_UpdateLoc() SQL error code: {0}.", num.ToString(CultureInfo.InvariantCulture));
				throw new UserProfileException(StringResourceManager.GetString("Exception_Property_cs7"));
			}
			DisplayNameLocalized.IsChanged = false;
			DescriptionLocalized.IsChanged = false;
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(830025845u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "CoreProperty::_UpdateLoc(): {0}.", ex);
			throw new UserProfileException(StringResourceManager.GetString("Exception_Property_cs8"));
		}
	}
}
