using System;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Defines a profile subtype property.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class ProfileSubtypeProperty : PropertyBase, IPrivacyPolicyItem
{
	internal const string xmlATR_ProfileSubtypeID = "ProfileSubtypeID";

	internal const string xmlATR_DisplayOrder = "DisplayOrder";

	private int m_ProfileSubtypeID;

	private string m_ProfileName;

	private ProfileTypeProperty m_TypeProperty;

	private bool m_AllowPolicyOverride;

	internal int m_DisplayOrder;

	private Privacy m_DefaultPrivacy;

	private bool m_UserOverridePrivacy;

	private PrivacyPolicy m_PrivacyPolicy;

	private bool m_IsUserEditable;

	private bool m_IsAdminEditable;

	private bool m_IsImported;

	private bool m_IsRequired;

	/// <summary>Gets or sets the property name.</summary>
	public override string Name
	{
		get
		{
			return m_TypeProperty.Name;
		}
		set
		{
			m_TypeProperty.Name = value;
		}
	}

	/// <summary>Gets the name of the profile associated with this profile subtype property.</summary>
	public string ProfileName => m_ProfileName;

	/// <summary>Gets a value indicating whether this is a section property.</summary>
	public override bool IsSection => m_TypeProperty.IsSection;

	/// <summary>Gets the display name for this property.</summary>
	public string DisplayName => m_TypeProperty.CoreProperty.DisplayName;

	/// <summary>Gets a value indicating whether this property is a user alias.</summary>
	public bool IsAlias => m_TypeProperty.CoreProperty.IsAlias & (Privacy.Public == DefaultPrivacy);

	/// <summary>Gets a value indicating whether a privacy policy override is allowed for this property.</summary>
	public bool AllowPolicyOverride => m_AllowPolicyOverride;

	/// <summary>Gets a value indicating whether this is a mandatory property.</summary>
	public bool IsRequired => m_IsRequired;

	/// <summary>Gets or sets a value indicating whether this property can be edited by users.</summary>
	public bool IsUserEditable
	{
		get
		{
			return m_IsUserEditable;
		}
		set
		{
			AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
			ExclusiveCheck(IsSection, "IsUserEditable");
			m_IsUserEditable = value;
			m_IsChanged = true;
		}
	}

	/// <summary>Gets a value indicating whether this property can be edited by an administrator.</summary>
	public bool IsAdminEditable => m_IsAdminEditable;

	/// <summary>Gets a value indicating whether this property has been imported.</summary>
	public bool IsImported => m_IsImported;

	[Obsolete("Use DefaultPrivacy and UserOverridePrivacy properties to set privacy settings")]
	internal bool IsPrivate
	{
		get
		{
			return Privacy.Private == DefaultPrivacy;
		}
		set
		{
			AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
			ExclusiveCheck(IsSection, "IsPrivate");
			DefaultPrivacy = ((!value) ? Privacy.Public : Privacy.Private);
			m_IsChanged = true;
		}
	}

	/// <summary>Gets or sets the default privacy for this property.</summary>
	public Privacy DefaultPrivacy
	{
		get
		{
			return m_DefaultPrivacy;
		}
		set
		{
			if (value != m_DefaultPrivacy)
			{
				AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
				ExclusiveCheck(IsSection, "DefaultPrivacy");
				if (!AllowPolicyOverride)
				{
					throw new UpdateSystemFieldException(StringResourceManager.GetString("Exception_Property_cs29"));
				}
				if (m_TypeProperty.IsReplicable && value != Privacy.Public)
				{
					throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_Property_cs30"));
				}
				m_DefaultPrivacy = value;
				m_IsChanged = true;
			}
		}
	}

	/// <summary>Gets or sets a value indicating whether a user is allowed to override the privacy for this property.</summary>
	public bool UserOverridePrivacy
	{
		get
		{
			return m_UserOverridePrivacy;
		}
		set
		{
			if (value != m_UserOverridePrivacy)
			{
				AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
				ExclusiveCheck(IsSection, "UserOverridePrivacy");
				if (!AllowPolicyOverride)
				{
					throw new UpdateSystemFieldException(StringResourceManager.GetString("Exception_Property_cs31"));
				}
				if (m_TypeProperty.IsReplicable && value)
				{
					throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_Property_cs32"));
				}
				m_UserOverridePrivacy = value;
				m_IsChanged = true;
			}
		}
	}

	/// <summary>Gets or sets the privacy policy for this property.</summary>
	public PrivacyPolicy PrivacyPolicy
	{
		get
		{
			return m_PrivacyPolicy;
		}
		set
		{
			if (value != m_PrivacyPolicy)
			{
				AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
				ExclusiveCheck(IsSection, "PrivacyPolicy");
				if (!IsSection && !AllowPolicyOverride)
				{
					throw new UpdateSystemFieldException(StringResourceManager.GetString("Exception_Property_cs34"));
				}
				m_PrivacyPolicy = value;
				m_IsChanged = true;
			}
		}
	}

	/// <summary>Gets position in the display order for this property.</summary>
	public int DisplayOrder => m_DisplayOrder;

	/// <summary>Gets the core property that matches this profile subtype property.</summary>
	public CoreProperty CoreProperty => m_TypeProperty.CoreProperty;

	/// <summary>Gets the profile type property that matches this profile subtype property.</summary>
	public ProfileTypeProperty TypeProperty => m_TypeProperty;

	internal override string URI => m_TypeProperty.URI;

	internal override long PropertyID => m_TypeProperty.PropertyID;

	internal ProfileSubtypeProperty(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionId, ProfileTypeProperty typeProperty, int subTypeId)
		: base(userProfileApplicationProxy, partitionId)
	{
		m_ProfileSubtypeID = subTypeId;
		m_TypeProperty = typeProperty;
		m_DefaultPrivacy = Privacy.NotSet;
		m_PrivacyPolicy = PrivacyPolicy.Disabled;
		m_IsImported = MemberGroup.groupPropertyDefinitions[subTypeId].isImport;
		m_IsUserEditable = MemberGroup.groupPropertyDefinitions[subTypeId].isEditable;
		m_IsAdminEditable = MemberGroup.groupPropertyDefinitions[subTypeId].isAdminEditOnly;
		m_IsRequired = true;
	}

	internal ProfileSubtypeProperty(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, ProfileTypeProperty typeProperty, int profileSubtypeID, bool isNew)
		: base(userProfileApplicationProxy, partitionID)
	{
		m_ProfileSubtypeID = profileSubtypeID;
		if (typeProperty == null)
		{
			throw new PropertyNotDefinedException(StringResourceManager.GetString("Exception_Property_cs0"));
		}
		if (isNew)
		{
			m_TypeProperty = typeProperty;
			m_DefaultPrivacy = Privacy.Private;
			m_PrivacyPolicy = PrivacyPolicy.OptIn;
			m_IsAdminEditable = true;
			m_AllowPolicyOverride = true;
		}
		else
		{
			m_TypeProperty = typeProperty;
			LoadPropertyDefinition();
			base.IsNewProperty = false;
		}
	}

	internal ProfileSubtypeProperty(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, ProfileTypeProperty typeProperty, IDataRecord record)
		: base(userProfileApplicationProxy, partitionID, record)
	{
		if (typeProperty == null)
		{
			throw new PropertyNotDefinedException(StringResourceManager.GetString("Exception_Property_cs0"));
		}
		m_TypeProperty = typeProperty;
		LoadPropertyDefinition(record);
	}

	/// <summary>Commits changes to this profile subtype property's definition to the user profile database.</summary>
	public override void Commit()
	{
		AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
		Commit(forceChange: false);
	}

	protected override void AddToCollection()
	{
		base.ProfilePropertyManager.GetProfileSubtypeProperties(ProfileName).AddToCollections(this);
	}

	internal override void ActionValidate(DBAction action)
	{
	}

	internal override void TypeValidate(DBAction action)
	{
	}

	protected override void LoadPropertyDefinition()
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetProfileSubtypePropertyInfo");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@PropertyID", SqlDbType.Int);
		sqlParameter.Value = PropertyID;
		sqlParameter = sqlCommand.Parameters.Add("@ProfileSubtypeID", SqlDbType.Int);
		sqlParameter.Value = m_ProfileSubtypeID;
		LoadPropertyDefinition(profileDatabaseSqlSession, sqlCommand, IsSection);
	}

	protected override void LoadPropertyDefinition(IDataRecord record)
	{
		string text = "ProfileName";
		try
		{
			m_ProfileName = (string)record["ProfileName"];
			text = "DisplayOrder";
			m_DisplayOrder = (int)record["DisplayOrder"];
			text = "ProfileSubtypeID";
			m_ProfileSubtypeID = (int)record["ProfileSubtypeID"];
			if (!IsSection)
			{
				text = "IsPolicyOverridable";
				m_AllowPolicyOverride = ReadDataRecord(record, text, defaultValue: false);
				text = "DefaultItemSecurity";
				m_DefaultPrivacy = ReadDataRecord(record, text, Privacy.NotSet);
				text = "IsItemSecurityOverridable";
				m_UserOverridePrivacy = ReadDataRecord(record, text, defaultValue: false);
				text = "Policy";
				m_PrivacyPolicy = ReadDataRecord(record, text, PrivacyPolicy.Mandatory);
				text = "IsEditable";
				m_IsAdminEditable = ReadDataRecord(record, text, defaultValue: false);
				text = "m_IsUserEditable";
				m_IsUserEditable = ReadDataRecord(record, "IsEditable", defaultValue: false) & !ReadDataRecord(record, "IsAdminEditOnly", defaultValue: false);
				text = "IsImport";
				m_IsImported = ReadDataRecord(record, text, defaultValue: false);
				text = "IsUpgrade";
				m_IsUpgrade = ReadDataRecord(record, text, defaultValue: false);
				text = "IsUpgradePrivate";
				m_IsUpgradePrivate = ReadDataRecord(record, text, defaultValue: false);
				text = "m_PrivacyPolicy";
				m_IsRequired = PrivacyPolicy.Mandatory == m_PrivacyPolicy;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2447564u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileSubtypeProperty.LoadPropertyDefinitionthrew Exception {0} while getting property {1} for profile name {2}", ex, text, m_ProfileName);
			throw;
		}
	}

	protected override void WriteRemovePropertyAttributesXML(XmlTextWriter xmlDoc)
	{
		xmlDoc.WriteAttributeString("PropertyType", "3");
		xmlDoc.WriteAttributeString("ID", m_ProfileSubtypeID.ToString(CultureInfo.InvariantCulture.NumberFormat));
	}

	protected override void WriteUpdatePropertyAttributesXML(XmlTextWriter xmlDoc, DBAction action)
	{
		xmlDoc.WriteAttributeString("PropertyType", "3");
		xmlDoc.WriteAttributeString("ID", m_ProfileSubtypeID.ToString(CultureInfo.InvariantCulture.NumberFormat));
		int defaultPrivacy = (int)m_DefaultPrivacy;
		xmlDoc.WriteAttributeString("DefaultPrivacy", defaultPrivacy.ToString(CultureInfo.InvariantCulture.NumberFormat));
		xmlDoc.WriteAttributeString("UserOverridePrivacy", m_UserOverridePrivacy ? "1" : "0");
		int privacyPolicy = (int)m_PrivacyPolicy;
		xmlDoc.WriteAttributeString("PrivacyPolicy", privacyPolicy.ToString(CultureInfo.InvariantCulture.NumberFormat));
		xmlDoc.WriteAttributeString("IsEditable", (m_IsUserEditable | m_IsAdminEditable) ? "1" : "0");
		xmlDoc.WriteAttributeString("IsAdminEditOnly", (m_IsAdminEditable & !m_IsUserEditable) ? "1" : "0");
		xmlDoc.WriteAttributeString("IsUpgrade", IsUpgrade ? "1" : "0");
		xmlDoc.WriteAttributeString("IsUpgradePrivate", IsUpgradePrivate ? "1" : "0");
	}

	/// <summary>Writes to XML the property attributes, in display order, required for updating.</summary>
	/// <param name="xmlDoc">The XmlWriter that generates the XML stream.</param>
	public void WriteDisplayOrderUpdatePropertyAttributesXML(XmlWriter xmlDoc)
	{
		if (xmlDoc == null)
		{
			throw new ArgumentNullException("xmlDoc");
		}
		xmlDoc.WriteStartElement("PROPERTY");
		xmlDoc.WriteAttributeString("PropertyName", Name);
		xmlDoc.WriteAttributeString("ProfileSubtypeID", m_ProfileSubtypeID.ToString(CultureInfo.InvariantCulture.NumberFormat));
		xmlDoc.WriteAttributeString("DisplayOrder", DisplayOrder.ToString(NumberFormatInfo.InvariantInfo));
		xmlDoc.WriteEndElement();
	}

	private T ReadDataRecord<T>(IDataRecord record, string propName, T defaultValue)
	{
		T result = defaultValue;
		if (record[propName] != null)
		{
			try
			{
				result = (T)record[propName];
			}
			catch (InvalidCastException)
			{
				ULS.SendTraceTag(4305484u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileSubtypeProperty.LoadPropertyDefinition InvalidCastException while getting property {0} for profile name {1}", propName, m_ProfileName);
			}
		}
		else
		{
			ULS.SendTraceTag(4305485u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileSubtypeProperty.LoadPropertyDefinition property {0} is NULL for Profile Name {1}", propName, m_ProfileName);
		}
		return result;
	}
}
