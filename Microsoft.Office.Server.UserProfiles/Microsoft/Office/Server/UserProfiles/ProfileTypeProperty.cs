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

/// <summary>Defines a profile type property.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class ProfileTypeProperty : PropertyBase
{
	internal const string xmlATR_ProfileType = "ProfileType";

	private ProfileType m_ProfileTypeID;

	private CoreProperty m_CoreProperty;

	private bool m_IsEventLog;

	private bool m_Replicable;

	private bool m_IsSystem;

	private bool m_IsVisibleOnEditor;

	private bool m_IsVisibleOnViewer;

	private int m_MaxShown;

	/// <summary>Gets or sets a value for the property name.</summary>
	public override string Name
	{
		get
		{
			return m_CoreProperty.Name;
		}
		set
		{
			m_CoreProperty.Name = value;
		}
	}

	/// <summary>Gets a value indicating whether this is a section property.</summary>
	public override bool IsSection => m_CoreProperty.IsSection;

	/// <summary>Gets or sets a value indicating whether changes to this property are returned for change tracking.</summary>
	public bool IsEventLog
	{
		get
		{
			return m_IsEventLog;
		}
		set
		{
			AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
			ExclusiveCheck(IsSection, "IsEventLog");
			m_IsEventLog = value;
			m_IsChanged = true;
		}
	}

	/// <summary>Gets or sets a value indicating whether this property should be replicated to Microsoft SharePoint Foundation 2010 sites.</summary>
	public bool IsReplicable
	{
		get
		{
			return m_Replicable;
		}
		set
		{
			if (value != m_Replicable)
			{
				AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
				ExclusiveCheck(IsSection, "Replicable");
				m_Replicable = value;
				m_IsChanged = true;
			}
		}
	}

	/// <summary>Gets a value indicating whether this is a system-reserved property.</summary>
	public bool IsSystem => m_IsSystem;

	/// <summary>Gets or sets a value indicating whether this property is visible on the profile editing page.</summary>
	public bool IsVisibleOnEditor
	{
		get
		{
			return m_IsVisibleOnEditor;
		}
		set
		{
			AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
			ExclusiveCheck(IsSection, "IsVisibleOnEditor");
			m_IsVisibleOnEditor = value;
			m_IsChanged = true;
		}
	}

	/// <summary>Gets a value indicating whether this property is visible on the default profile viewer page.</summary>
	public bool IsVisibleOnViewer
	{
		get
		{
			return m_IsVisibleOnViewer;
		}
		set
		{
			AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
			ExclusiveCheck(IsSection, "Please remove it if you don't want this section. IsVisibleOnViewer");
			m_IsVisibleOnViewer = value;
			m_IsChanged = true;
		}
	}

	/// <summary>Gets a value indicating whether the maximum number of multivalue options will be shown on the edit profile page.</summary>
	public int MaximumShown
	{
		get
		{
			return m_MaxShown;
		}
		set
		{
			AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
			ExclusiveCheck(IsSection, "MaximumShown");
			m_MaxShown = value;
			m_IsChanged = true;
		}
	}

	/// <summary>Returns the core property that matches this profile type property.</summary>
	public CoreProperty CoreProperty => m_CoreProperty;

	internal override string URI => m_CoreProperty.URI;

	internal override long PropertyID => m_CoreProperty.PropertyID;

	internal ProfileType ProfileType => m_ProfileTypeID;

	internal ProfileTypeProperty(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, CoreProperty coreProperty)
		: base(userProfileApplicationProxy, partitionID)
	{
		if (coreProperty == null)
		{
			throw new PropertyNotDefinedException(StringResourceManager.GetString("Exception_Property_cs0"));
		}
		m_ProfileTypeID = ProfileType.Group;
		m_CoreProperty = coreProperty;
		m_IsVisibleOnEditor = MemberGroup.groupPropertyDefinitions[coreProperty.PropertyID].isVisible;
		m_IsEventLog = MemberGroup.groupPropertyDefinitions[coreProperty.PropertyID].isEventLog;
		m_Replicable = MemberGroup.groupPropertyDefinitions[coreProperty.PropertyID].isReplicable;
		m_IsSystem = MemberGroup.groupPropertyDefinitions[coreProperty.PropertyID].isSystem;
		m_IsVisibleOnViewer = MemberGroup.groupPropertyDefinitions[coreProperty.PropertyID].isVisibleOnViewer;
		base.IsNewProperty = false;
	}

	internal ProfileTypeProperty(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, CoreProperty coreProperty, ProfileType type, bool isNew)
		: base(userProfileApplicationProxy, partitionID)
	{
		m_ProfileTypeID = type;
		if (coreProperty == null)
		{
			throw new PropertyNotDefinedException(StringResourceManager.GetString("Exception_Property_cs0"));
		}
		if (isNew)
		{
			m_CoreProperty = coreProperty;
			m_IsVisibleOnEditor = true;
			m_MaxShown = 10;
			if (m_CoreProperty.IsSection)
			{
				m_IsVisibleOnViewer = true;
			}
		}
		else
		{
			m_CoreProperty = coreProperty;
			LoadPropertyDefinition();
			base.IsNewProperty = false;
		}
	}

	internal ProfileTypeProperty(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, CoreProperty coreProperty, IDataRecord record)
		: base(userProfileApplicationProxy, partitionID, record)
	{
		if (coreProperty == null)
		{
			throw new PropertyNotDefinedException(StringResourceManager.GetString("Exception_Property_cs0"));
		}
		m_CoreProperty = coreProperty;
		LoadPropertyDefinition(record);
	}

	/// <summary>Commits changes to this profile subtype property's definition to the user profile database. </summary>
	public override void Commit()
	{
		Commit(forceChange: false);
	}

	protected override void AddToCollection()
	{
		base.ProfilePropertyManager.GetProfileTypeProperties(ProfileType).AddToCollections(this);
	}

	internal override void ActionValidate(DBAction action)
	{
		switch (action)
		{
		case DBAction.Delete:
			if (IsSystem)
			{
				throw new UpdateSystemFieldException(StringResourceManager.GetString("Exception_Property_cs36"));
			}
			break;
		default:
			throw new InvalidOperationException(StringResourceManager.GetString("Exception_Property_cs37"));
		case DBAction.Insert:
		case DBAction.Update:
			break;
		}
	}

	internal override void TypeValidate(DBAction action)
	{
		if (m_CoreProperty.IsSection || action == DBAction.Delete)
		{
			return;
		}
		try
		{
			PropertyDataType propertyDataType = m_CoreProperty.ValidateType();
			if (IsEventLog && propertyDataType.SqlType == "varbinary")
			{
				throw new InvalidDataTypeException(StringResourceManager.GetString("Exception_Property_cs20"));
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

	protected override void LoadPropertyDefinition()
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetProfileTypePropertyInfo");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@PropertyID", SqlDbType.Int);
		sqlParameter.Value = m_CoreProperty.PropertyID;
		sqlParameter = sqlCommand.Parameters.Add("@ProfileTypeID", SqlDbType.Int);
		sqlParameter.Value = m_ProfileTypeID;
		LoadPropertyDefinition(profileDatabaseSqlSession, sqlCommand, m_CoreProperty.IsSection);
	}

	protected override void LoadPropertyDefinition(IDataRecord record)
	{
		m_ProfileTypeID = (ProfileType)(short)record["ProfileTypeID"];
		m_IsVisibleOnEditor = (bool)record["IsVisible"];
		m_IsVisibleOnViewer = (bool)record["IsVisibleOnViewer"];
		m_MaxShown = (int)record["MaximumShown"];
		if (!m_CoreProperty.IsSection)
		{
			m_IsSystem = (bool)record["IsSystem"];
			m_IsEventLog = (bool)record["IsEventLog"];
			m_Replicable = (bool)record["Replicable"];
			m_IsUpgrade = (bool)record["IsUpgrade"];
			m_IsUpgradePrivate = (bool)record["IsUpgradePrivate"];
		}
	}

	protected override void WriteRemovePropertyAttributesXML(XmlTextWriter xmlDoc)
	{
		xmlDoc.WriteAttributeString("PropertyType", "2");
		int profileTypeID = (int)m_ProfileTypeID;
		xmlDoc.WriteAttributeString("ID", profileTypeID.ToString(CultureInfo.InvariantCulture.NumberFormat));
	}

	protected override void WriteUpdatePropertyAttributesXML(XmlTextWriter xmlDoc, DBAction action)
	{
		xmlDoc.WriteAttributeString("PropertyType", "2");
		int profileTypeID = (int)m_ProfileTypeID;
		xmlDoc.WriteAttributeString("ID", profileTypeID.ToString(CultureInfo.InvariantCulture.NumberFormat));
		xmlDoc.WriteAttributeString("Replicable", m_Replicable ? "1" : "0");
		xmlDoc.WriteAttributeString("IsEventLog", m_IsEventLog ? "1" : "0");
		xmlDoc.WriteAttributeString("IsVisible", m_IsVisibleOnEditor ? "1" : "0");
		xmlDoc.WriteAttributeString("IsVisibleOnViewer", m_IsVisibleOnViewer ? "1" : "0");
		xmlDoc.WriteAttributeString("MaximumShown", m_MaxShown.ToString(CultureInfo.InvariantCulture.NumberFormat));
		xmlDoc.WriteAttributeString("IsUpgrade", IsUpgrade ? "1" : "0");
		xmlDoc.WriteAttributeString("IsUpgradePrivate", IsUpgradePrivate ? "1" : "0");
	}
}
