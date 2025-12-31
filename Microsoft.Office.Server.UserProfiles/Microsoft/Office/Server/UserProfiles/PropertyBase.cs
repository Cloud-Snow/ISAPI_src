using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the abstract class that defines the basic elements of a profile property.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class PropertyBase
{
	/// <summary>Represents the enumeration of the database transactions available for profile properties.</summary>
	public enum DBAction
	{
		/// <summary />
		Insert,
		/// <summary />
		Update,
		/// <summary />
		Delete
	}

	internal const string xmlROOT = "MSPROFILE";

	internal const string xmlELE_Property = "PROPERTY";

	internal const string xmlATR_PropertyName = "PropertyName";

	internal const string xmlATR_PropertyType = "PropertyType";

	internal const string xmlATR_ID = "ID";

	internal const string xmlATR_UpdateFlag = "bUpdate";

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	internal Guid m_partitionID;

	private bool m_IsNewProperty;

	internal bool m_IsChanged;

	internal bool m_IsUpgrade;

	internal bool m_IsUpgradePrivate;

	/// <summary>Gets or sets a value for the property name.</summary>
	public abstract string Name { get; set; }

	/// <summary>Gets a value indicating whether this is a section property.</summary>
	public abstract bool IsSection { get; }

	/// <summary>Gets or sets a value indicating whether this property exists in a previously upgraded installation.</summary>
	public virtual bool IsUpgrade
	{
		get
		{
			return m_IsUpgrade;
		}
		set
		{
			AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
			ExclusiveCheck(IsSection, "IsUpgrade");
			m_IsUpgrade = value;
			m_IsChanged = true;
		}
	}

	/// <summary>Gets or sets a value indicating whether this property exists in a previously upgraded installation.</summary>
	public virtual bool IsUpgradePrivate
	{
		get
		{
			return m_IsUpgradePrivate;
		}
		set
		{
			AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
			ExclusiveCheck(IsSection, "IsUpgradePrivate");
			m_IsUpgradePrivate = value;
			m_IsChanged = true;
		}
	}

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy => m_UserProfileApplicationProxy;

	/// <summary>Gets the GUID that uniquely identifies the current partition for this property.</summary>
	protected internal Guid PartitionID => m_partitionID;

	internal abstract long PropertyID { get; }

	internal abstract string URI { get; }

	internal bool IsNewProperty
	{
		get
		{
			return m_IsNewProperty;
		}
		set
		{
			m_IsNewProperty = value;
		}
	}

	internal ProfilePropertyManager ProfilePropertyManager => ProfilePropertyManager.Get(m_UserProfileApplicationProxy, m_partitionID);

	internal ConnectionManager ConnectionManager => new ConnectionManager(m_UserProfileApplicationProxy, m_partitionID);

	internal PropertyBase(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		Initialize(userProfileApplicationProxy, partitionID);
		m_IsNewProperty = true;
		m_IsChanged = true;
	}

	internal PropertyBase(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, IDataRecord record)
	{
		Initialize(userProfileApplicationProxy, partitionID);
	}

	private void Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
	}

	/// <summary>Commits changes to this property’s definition to the user profile database.</summary>
	public abstract void Commit();

	internal void ExclusiveCheck(bool isExclusive, string property)
	{
		if (isExclusive)
		{
			if (IsSection)
			{
				throw new UpdateReadOnlyFieldException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Property_ExclusiveCheck_Section"), new object[2] { property, Name }));
			}
			throw new UpdateReadOnlyFieldException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Property_ExclusiveCheck_Property"), new object[2] { property, Name }));
		}
	}

	internal abstract void ActionValidate(DBAction action);

	internal abstract void TypeValidate(DBAction action);

	internal virtual void InitializeLocalizedText(SqlDataReader dr)
	{
	}

	internal void RemoveAllMappings()
	{
		if ((!(GetType() == typeof(CoreProperty)) && !(GetType() == typeof(ProfileTypeProperty)) && !(GetType() == typeof(ProfileSubtypeProperty))) || null == UserProfileApplicationProxy)
		{
			return;
		}
		UserProfileConfigManager userProfileConfigManager = new UserProfileConfigManager(UserProfileApplicationProxy, PartitionID);
		ConnectionManager connectionManager = userProfileConfigManager.ConnectionManager;
		if (connectionManager == null)
		{
			return;
		}
		foreach (Connection item in connectionManager)
		{
			if (item.PropertyMapping != null)
			{
				item.PropertyMapping[Name]?.Delete();
				item.PropertyMapping.RemoveAllExportMappingsForAttribute(Name);
			}
		}
	}

	/// <summary>Updates any localized data associated with the property.</summary>
	protected virtual void UpdateLocalizedData()
	{
	}

	internal void AdminCheck(string message)
	{
		if (!ProfileManagerBase.CanManagePeople(m_UserProfileApplicationProxy))
		{
			throw new UnauthorizedAccessException(message);
		}
	}

	/// <summary>Pushes an updated property definition to the user profile database.</summary>
	/// <param name="forceChange"></param>
	protected void Commit(bool forceChange)
	{
		AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
		PropertyBase[] array = new PropertyBase[1] { this };
		if (m_IsNewProperty)
		{
			Update(m_UserProfileApplicationProxy, m_partitionID, array, null, null);
			AddToCollection();
			ULS.SendTraceTag(830025850u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}: New profile property created: {1}", GetType(), Name);
		}
		else if (m_IsChanged || forceChange)
		{
			Update(m_UserProfileApplicationProxy, m_partitionID, null, array, null);
			ULS.SendTraceTag(830026035u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}: Profile property updated: {1}", GetType(), Name);
		}
	}

	protected abstract void AddToCollection();

	/// <summary>Reloads a property definition and performs any necessary cleanup.</summary>
	protected virtual void PostAddedCleanup()
	{
		LoadPropertyDefinition();
		m_IsChanged = false;
		m_IsNewProperty = false;
	}

	/// <summary>Reloads a property definition and performs any necessary cleanup.</summary>
	protected virtual void PostUpdatedCleanup()
	{
		m_IsChanged = false;
	}

	/// <summary>Loads the property definition from the database.</summary>
	protected abstract void LoadPropertyDefinition();

	/// <summary>Loads the property definition that is defined by the specified data record from the database.</summary>
	/// <param name="record"></param>
	protected abstract void LoadPropertyDefinition(IDataRecord record);

	internal void LoadPropertyDefinition(SqlSession sqlSession, SqlCommand cmd, bool isSection)
	{
		try
		{
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(cmd);
			if (sqlDataReader.Read())
			{
				LoadPropertyDefinition(sqlDataReader);
				return;
			}
			if (isSection)
			{
				throw new PropertyNotDefinedException(StringResourceManager.GetString("Exception_Property_cs15"));
			}
			throw new PropertyNotDefinedException(StringResourceManager.GetString("Exception_Property_cs15Property"));
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(830026036u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}::_LoadPropertyDefinition(): {1}.", GetType(), ex);
			throw new UserProfileException(StringResourceManager.GetString("Exception_Property_cs16"));
		}
	}

	/// <summary>Writes to XML the property attributes required for removing.</summary>
	/// <param name="xmlDoc"></param>
	protected abstract void WriteRemovePropertyAttributesXML(XmlTextWriter xmlDoc);

	/// <summary>Writes to XML the property attributes required for updating.</summary>
	/// <param name="xmlDoc"></param>
	/// <param name="action"></param>
	protected abstract void WriteUpdatePropertyAttributesXML(XmlTextWriter xmlDoc, DBAction action);

	private void WriteRemovePropertyXML(XmlTextWriter xmlDoc)
	{
		xmlDoc.WriteStartElement("PROPERTY");
		xmlDoc.WriteAttributeString("PropertyName", Name);
		WriteRemovePropertyAttributesXML(xmlDoc);
		xmlDoc.WriteEndElement();
	}

	private void WriteUpdatePropertyXML(XmlTextWriter xmlDoc, DBAction action)
	{
		if (action == DBAction.Delete)
		{
			throw new InvalidOperationException(StringResourceManager.GetString("Exception_Property_cs37"));
		}
		xmlDoc.WriteStartElement("PROPERTY");
		xmlDoc.WriteAttributeString("PropertyName", Name);
		xmlDoc.WriteAttributeString("bUpdate", (action == DBAction.Update) ? "1" : "0");
		WriteUpdatePropertyAttributesXML(xmlDoc, action);
		xmlDoc.WriteEndElement();
	}

	private static void ActionValidate(IEnumerable addPropertyList, IEnumerable updatePropertyList, IEnumerable removePropertyList)
	{
		if (addPropertyList != null)
		{
			foreach (PropertyBase addProperty in addPropertyList)
			{
				addProperty.ActionValidate(DBAction.Insert);
			}
		}
		if (removePropertyList != null)
		{
			foreach (PropertyBase removeProperty in removePropertyList)
			{
				removeProperty.ActionValidate(DBAction.Delete);
			}
		}
		if (updatePropertyList == null)
		{
			return;
		}
		foreach (PropertyBase updateProperty in updatePropertyList)
		{
			updateProperty.ActionValidate(DBAction.Update);
		}
	}

	private static void TypeValidate(IEnumerable addPropertyList, IEnumerable updatePropertyList)
	{
		if (addPropertyList != null)
		{
			foreach (PropertyBase addProperty in addPropertyList)
			{
				addProperty.TypeValidate(DBAction.Insert);
			}
		}
		if (updatePropertyList == null)
		{
			return;
		}
		foreach (PropertyBase updateProperty in updatePropertyList)
		{
			updateProperty.TypeValidate(DBAction.Update);
		}
	}

	private static object GetRemovePropertyListXML(IEnumerable removePropertyList)
	{
		if (removePropertyList == null)
		{
			return DBNull.Value;
		}
		using StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		using (XmlTextWriter xmlTextWriter = new XmlTextWriter(stringWriter))
		{
			xmlTextWriter.WriteStartDocument();
			xmlTextWriter.WriteStartElement("MSPROFILE");
			foreach (PropertyBase removeProperty in removePropertyList)
			{
				removeProperty.WriteRemovePropertyXML(xmlTextWriter);
			}
			xmlTextWriter.WriteEndElement();
		}
		return stringWriter.ToString();
	}

	private static void WriteUpdatePropertyListXML(XmlTextWriter xmlDoc, IEnumerable propertyList, DBAction action)
	{
		if (propertyList == null)
		{
			return;
		}
		foreach (PropertyBase property in propertyList)
		{
			property.WriteUpdatePropertyXML(xmlDoc, action);
		}
	}

	private static object GetUpdatePropertyListXML(IEnumerable addPropertyList, IEnumerable updatePropertyList)
	{
		if (addPropertyList == null && updatePropertyList == null)
		{
			return DBNull.Value;
		}
		using StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		using (XmlTextWriter xmlTextWriter = new XmlTextWriter(stringWriter))
		{
			xmlTextWriter.WriteStartDocument();
			xmlTextWriter.WriteStartElement("MSPROFILE");
			WriteUpdatePropertyListXML(xmlTextWriter, addPropertyList, DBAction.Insert);
			WriteUpdatePropertyListXML(xmlTextWriter, updatePropertyList, DBAction.Update);
			xmlTextWriter.WriteEndElement();
		}
		return stringWriter.ToString();
	}

	internal static void Update(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, IEnumerable addPropertyList, IEnumerable updatePropertyList, IEnumerable removePropertyList)
	{
		SPUtility.ValidateFormDigest();
		ActionValidate(addPropertyList, updatePropertyList, removePropertyList);
		TypeValidate(addPropertyList, updatePropertyList);
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = userProfileApplicationProxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_UpdateProperty");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@RemovePropertyList", SqlDbType.Xml).Value = GetRemovePropertyListXML(removePropertyList);
			sqlCommand.Parameters.Add("@UpdatePropertyList", SqlDbType.Xml).Value = GetUpdatePropertyListXML(addPropertyList, updatePropertyList);
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (!sqlDataReader.Read())
				{
					throw new NoErrorFeedBackException(StringResourceManager.GetString("Exception_Property_cs35"));
				}
				int num = (int)sqlDataReader["Error"];
				int num2 = (int)sqlDataReader["XMLRemovePropertyErr"];
				int num3 = (int)sqlDataReader["XMLUpdatePropertyErr"];
				if (num > 0)
				{
					switch (num)
					{
					case 61:
					case 71:
					case 81:
						throw new DuplicateEntryException(StringResourceManager.GetString("Exception_Property_cs9"));
					case 50:
					{
						StringBuilder stringBuilder = new StringBuilder("");
						bool flag = true;
						if (sqlDataReader.NextResult())
						{
							while (sqlDataReader.Read())
							{
								if (flag)
								{
									stringBuilder.Append((string)sqlDataReader["OrgleName"]);
									flag = false;
								}
								else
								{
									stringBuilder.Append(";");
									stringBuilder.Append((string)sqlDataReader["OrgleName"]);
								}
							}
							throw new PropertyInUseException(StringResourceManager.GetString("Exception_Property_cs10"), stringBuilder.ToString());
						}
						throw new UserProfileException(StringResourceManager.GetString("PropertyRemoveError"));
					}
					case 5001:
						throw new PropertyNotEditableException(StringResourceManager.GetString("Exception_Property_cs11"));
					default:
						throw new CommitFailedException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Property_cs12"), new object[3]
						{
							num.ToString(NumberFormatInfo.InvariantInfo),
							num2.ToString(NumberFormatInfo.InvariantInfo),
							num3.ToString(NumberFormatInfo.InvariantInfo)
						}));
					}
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(830026038u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PropertyBase::Update(): {0}.", ex);
				throw new UserProfileException(StringResourceManager.GetString("Exception_Property_cs13"));
			}
			if (addPropertyList != null)
			{
				foreach (PropertyBase addProperty in addPropertyList)
				{
					addProperty.PostAddedCleanup();
				}
			}
			if (updatePropertyList != null)
			{
				foreach (PropertyBase updateProperty in updatePropertyList)
				{
					updateProperty.PostUpdatedCleanup();
				}
			}
			if (addPropertyList != null)
			{
				foreach (PropertyBase addProperty2 in addPropertyList)
				{
					addProperty2.UpdateLocalizedData();
				}
			}
			if (updatePropertyList != null)
			{
				foreach (PropertyBase updateProperty2 in updatePropertyList)
				{
					updateProperty2.UpdateLocalizedData();
				}
			}
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IncrementDataCacheVersion(userProfileApplicationProxy, partitionID);
	}
}
