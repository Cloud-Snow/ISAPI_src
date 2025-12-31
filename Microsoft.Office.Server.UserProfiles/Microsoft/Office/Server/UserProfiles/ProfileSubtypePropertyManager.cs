using System;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Manages property definitions for profile subtypes.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ProfileSubtypePropertyManager : PropertyBaseManager<ProfileSubtypeProperty>
{
	private int m_ProfileSubtypeID;

	private ProfileTypePropertyManager m_ProfileTypePropertyManager;

	private bool m_HasOrderChanged;

	private int m_ReplicableSchemaVersion;

	internal int ReplicableSchemaVersion => m_ReplicableSchemaVersion;

	internal CorePropertyManager CorePropertyManager => m_ProfileTypePropertyManager.CorePropertyManager;

	internal ProfileTypePropertyManager TypePropertyManager => m_ProfileTypePropertyManager;

	internal ProfileSubtypePropertyManager(SPServiceContext serviceContext, ProfileTypePropertyManager manager, int profileSubtypeID)
		: base(serviceContext)
	{
		Initialize(manager, profileSubtypeID);
	}

	internal ProfileSubtypePropertyManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, ProfileTypePropertyManager manager, int profileSubtypeID)
		: base(userProfileApplicationProxy, partitionID)
	{
		Initialize(manager, profileSubtypeID);
	}

	private void Initialize(ProfileTypePropertyManager manager, int profileSubtypeID)
	{
		m_ProfileSubtypeID = profileSubtypeID;
		m_ProfileTypePropertyManager = manager;
		LoadProperties();
	}

	/// <summary>Clear’s the data associated with this property instance.</summary>
	public sealed override void Reset()
	{
		base.Reset();
		m_HasOrderChanged = false;
	}

	/// <summary>Creates a new profile subtype property.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileSubtypeProperty" />
	/// .</returns>
	/// <param name="typeProperty">The profile type property on which to base this profile subtype property.</param>
	public ProfileSubtypeProperty Create(ProfileTypeProperty typeProperty)
	{
		AdminCheck(StringResourceManager.GetString("PropertyAddAccessPermissionError"));
		return new ProfileSubtypeProperty(m_UserProfileApplicationProxy, m_partitionID, typeProperty, m_ProfileSubtypeID, isNew: true);
	}

	/// <summary>Sets the display order of the property with the specified URI.</summary>
	/// <param name="propertyURI"></param>
	/// <param name="displayOrder"></param>
	public void SetDisplayOrderByPropertyURI(string propertyURI, int displayOrder)
	{
		SetDisplayOrder(propertyURI, null, null, displayOrder);
	}

	/// <summary>Sets the display order of the property with the specified name.</summary>
	/// <param name="propertyName"></param>
	/// <param name="displayOrder"></param>
	public void SetDisplayOrderByPropertyName(string propertyName, int displayOrder)
	{
		SetDisplayOrder(null, propertyName, null, displayOrder);
	}

	/// <summary>Sets the display order of the section property with the specified name.</summary>
	/// <param name="sectionName"></param>
	/// <param name="displayOrder"></param>
	public void SetDisplayOrderBySectionName(string sectionName, int displayOrder)
	{
		SetDisplayOrder(null, null, sectionName, displayOrder);
	}

	/// <summary>Sets the display order of the property or section property with the specified name.</summary>
	/// <param name="name"></param>
	/// <param name="isSection"></param>
	/// <param name="displayOrder"></param>
	public void SetDisplayOrderByName(string name, bool isSection, int displayOrder)
	{
		if (isSection)
		{
			SetDisplayOrderBySectionName(name, displayOrder);
		}
		else
		{
			SetDisplayOrderByPropertyName(name, displayOrder);
		}
	}

	/// <summary>Commits a change to the property’s display order to the database.</summary>
	public void CommitDisplayOrder()
	{
		AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
		if (!m_HasOrderChanged)
		{
			return;
		}
		SPUtility.ValidateFormDigest();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_UpdateProfileDisplay");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@UpdateList", SqlDbType.Xml);
			sqlParameter.Value = GetDisplayOrderUpdateListXML();
			try
			{
				using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
				{
					if (!sqlDataReader.Read())
					{
						throw new NoErrorFeedBackException(StringResourceManager.GetString("Exception_Property_cs35"));
					}
					int num = (int)sqlDataReader["XMLProfileErr"];
					int num2 = (int)sqlDataReader["XMLUpdateItemErr"];
					if (num > 0 || num2 > 0)
					{
						throw new CommitFailedException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Property_cs23"), new object[2]
						{
							num.ToString(NumberFormatInfo.InvariantInfo),
							num2.ToString(NumberFormatInfo.InvariantInfo)
						}));
					}
				}
				m_HasOrderChanged = false;
				Reset();
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(830025849u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PropertyCollection::CommitDisplayOrder(): {0}.", ex);
				throw new UserProfileException(StringResourceManager.GetString("Exception_Property_cs24"));
			}
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IncrementDataCacheVersion(m_UserProfileApplicationProxy, base.PartitionID);
	}

	internal sealed override SqlCommand LoadPropertyDataFromDB(out SqlSession sqlSession)
	{
		sqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out var dbSchema);
		SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetProfileSubtypePropertyInfo");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@ReplicableSchemaVersion", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.Output;
		sqlParameter = sqlCommand.Parameters.Add("@ProfileSubtypeID", SqlDbType.Int);
		sqlParameter.Value = m_ProfileSubtypeID;
		return sqlCommand;
	}

	internal sealed override SqlCommand LoadPropertyLocalizationDataFromDB(out SqlSession sqlSession)
	{
		return base.LoadPropertyLocalizationDataFromDB(out sqlSession);
	}

	/// <param name="cmd"></param>
	protected sealed override void PostLoadPropertyDataFromDB(SqlCommand cmd)
	{
		m_ReplicableSchemaVersion = (int)cmd.Parameters["@ReplicableSchemaVersion"].Value;
	}

	/// <param name="record"></param>
	protected sealed override ProfileSubtypeProperty CreateManagedClass(IDataRecord record)
	{
		long num = (long)record["PropertyID"];
		ProfileTypeProperty profileTypeProperty = null;
		bool flag = (bool)record["IsSection"];
		int num2 = 0;
		bool flag2 = true;
		while (flag2 && num2 <= 1)
		{
			flag2 = false;
			profileTypeProperty = ((!flag) ? m_ProfileTypePropertyManager.GetPropertyById(num) : m_ProfileTypePropertyManager.GetSectionById(num));
			if (profileTypeProperty == null && num2 == 0)
			{
				flag2 = true;
				m_ProfileTypePropertyManager.Reset();
				ULS.SendTraceTag(3981515u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "There is a cache miss for property {0} in m_ProfileTypePropertyManager. Resetting and retrying", num);
			}
			else if (profileTypeProperty == null)
			{
				ULS.SendTraceTag(3981516u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "There is a cache miss for property {0} in m_ProfileTypePropertyManager. Could not retrieve the property even after reset.", num);
				return null;
			}
			num2 = checked(num2 + 1);
		}
		return new ProfileSubtypeProperty(m_UserProfileApplicationProxy, m_partitionID, profileTypeProperty, record);
	}

	/// <summary>Compares the display order of two profile subtype properties.</summary>
	/// <param name="propertyA"></param>
	/// <param name="propertyB"></param>
	protected override int OrderCompare(ProfileSubtypeProperty propertyA, ProfileSubtypeProperty propertyB)
	{
		if (propertyA.DisplayOrder < propertyB.DisplayOrder)
		{
			return -1;
		}
		if (propertyA.DisplayOrder == propertyB.DisplayOrder)
		{
			return 0;
		}
		return 1;
	}

	/// <summary>Removes the specified property from the database.</summary>
	/// <param name="propertyURI"></param>
	/// <param name="propertyName"></param>
	/// <param name="sectionName"></param>
	protected override void Remove(string propertyURI, string propertyName, string sectionName)
	{
		AdminCheck(StringResourceManager.GetString("PropertyRemoveAccessPermissionError"));
		ProfileTypeProperty property = m_ProfileTypePropertyManager.GetProperty(propertyURI, propertyName, null, sectionName, null);
		ProfileSubtypeProperty property2 = new ProfileSubtypeProperty(m_UserProfileApplicationProxy, m_partitionID, property, m_ProfileSubtypeID, isNew: false);
		Remove(property2);
	}

	private string GetDisplayOrderUpdateListXML()
	{
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		XmlTextWriter xmlTextWriter = new XmlTextWriter(stringWriter);
		xmlTextWriter.WriteStartDocument();
		xmlTextWriter.WriteStartElement("MSPROFILE");
		foreach (ProfileSubtypeProperty property in base.Properties)
		{
			property.WriteDisplayOrderUpdatePropertyAttributesXML(xmlTextWriter);
		}
		xmlTextWriter.WriteEndElement();
		xmlTextWriter.Flush();
		xmlTextWriter.Close();
		string result = stringWriter.ToString();
		stringWriter.Close();
		return result;
	}

	private void SetDisplayOrder(string propertyURI, string propertyName, string sectionName, int displayOrder)
	{
		AdminCheck(StringResourceManager.GetString("PropertyUpdateAccessPermissionError"));
		ProfileSubtypeProperty property = GetProperty(propertyURI, propertyName, null, sectionName, null);
		if (property == null)
		{
			if (sectionName == null)
			{
				throw new PropertyNotDefinedException(StringResourceManager.GetString("Exception_Property_cs15Property"));
			}
			throw new PropertyNotDefinedException(StringResourceManager.GetString("Exception_Property_cs15"));
		}
		property.m_DisplayOrder = displayOrder;
		m_HasOrderChanged = true;
	}
}
