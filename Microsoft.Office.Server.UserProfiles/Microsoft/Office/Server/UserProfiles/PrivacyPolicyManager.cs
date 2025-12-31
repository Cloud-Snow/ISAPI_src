using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the privacy policy manager.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PrivacyPolicyManager
{
	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private Guid m_PartitionID;

	private Hashtable m_htPrivacyPolicy;

	internal Guid PartitionID => m_PartitionID;

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy => m_UserProfileApplicationProxy;

	/// <summary>Gets a privacy policy item by using the globally unique identifier (GUID) of the policy for the item.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.UserProfiles.IPrivacyPolicyItem" /> object.</returns>
	/// <param name="policyId">The globally unique identifier (GUID) of the policy for the item.</param>
	public IPrivacyPolicyItem this[Guid policyId]
	{
		get
		{
			EnsureAllItemsLoaded();
			PrivacyPolicyItem privacyPolicyItem = (PrivacyPolicyItem)m_htPrivacyPolicy[policyId];
			if (privacyPolicyItem == null)
			{
				throw new PrivacyPolicyNotFoundException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_PrivacyPolicyManager_cs1"), new object[1] { policyId.ToString() }));
			}
			return privacyPolicyItem;
		}
	}

	public IPrivacyPolicyItem this[string profileName, string profilePropertyName]
	{
		get
		{
			ProfileSubtypePropertyManager profileSubtypeProperties = ProfilePropertyManager.Get(UserProfileApplicationProxy, PartitionID).GetProfileSubtypeProperties(profileName);
			Property property = new Property(profileSubtypeProperties.GetPropertyByName(profilePropertyName));
			if (property == null)
			{
				throw new PrivacyPolicyNotFoundException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_PrivacyPolicyManager_cs2"), new object[1] { profilePropertyName }));
			}
			return property;
		}
	}

	/// <summary>Gets a privacy policy item by using the user profile property name.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.UserProfiles.IPrivacyPolicyItem" /> object.</returns>
	/// <param name="profilePropertyName">The user profile property name.</param>
	public IPrivacyPolicyItem this[string profilePropertyName] => this["UserProfile", profilePropertyName];

	internal PrivacyPolicyManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, Guid partitionID)
	{
		m_UserProfileApplicationProxy = proxy;
		m_PartitionID = partitionID;
	}

	/// <summary>Gets the shared singleton instance of the privacy policy manager.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyPolicyManager" /> object.</returns>
	public static PrivacyPolicyManager GetInstance()
	{
		return GetInstance(SPServiceContext.Current);
	}

	private static PrivacyPolicyManager GetInstance(SPServiceContext serviceContext)
	{
		if (serviceContext == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString("Exception_PrivacyPolicyManager_cs0"));
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext);
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return GetInstance(proxy, partitionID);
	}

	/// <summary>Gets the shared singleton instance of the privacy policy manager.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyPolicyManager" /> object.</returns>
	/// <param name="userProfileManager">A collection of UserProfile objects used to access user profile data.</param>
	public static PrivacyPolicyManager GetInstance(UserProfileManager userProfileManager)
	{
		if (userProfileManager == null)
		{
			throw new ArgumentNullException("userProfileManager");
		}
		return GetInstance(userProfileManager.UserProfileApplicationProxy, userProfileManager.PartitionID);
	}

	private static PrivacyPolicyManager GetInstance(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		return userProfileApplicationProxy.GetPrivacyPolicyManager(partitionID);
	}

	internal static PrivacyPolicyManager GetInstanceForProxy(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		return new PrivacyPolicyManager(userProfileApplicationProxy, partitionID);
	}

	/// <summary>Creates a privacy policy.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyItem" /> object.</returns>
	/// <param name="displayName">The display name for the new privacy policy.</param>
	/// <param name="group">The group that the new privacy policy belongs to.</param>
	/// <param name="policy">The privacy policy of the new policy.</param>
	/// <param name="defaultPrivacy">The default privacy setting of the new privacy policy.</param>
	/// <param name="canUserOverridePrivacy">Sets whether a user can override the privacy policy.</param>
	[Obsolete("This method is no longer supported.")]
	public PrivacyPolicyItem CreatePrivacyPolicy(string displayName, string group, PrivacyPolicy policy, Privacy defaultPrivacy, bool canUserOverridePrivacy)
	{
		throw new NotImplementedException();
	}

	/// <summary>Gets all the privacy policy items.</summary>
	/// <returns>An array of privacy policy items.</returns>
	public PrivacyPolicyItem[] GetAllItems()
	{
		EnsureAllItemsLoaded();
		return (PrivacyPolicyItem[])new ArrayList(m_htPrivacyPolicy.Values).ToArray(typeof(PrivacyPolicyItem));
	}

	private void EnsureAllItemsLoaded()
	{
		if (m_htPrivacyPolicy != null)
		{
			return;
		}
		lock (this)
		{
			if (m_htPrivacyPolicy != null)
			{
				return;
			}
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "privacy_getFeaturePolicy");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			Hashtable hashtable = new Hashtable();
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				while (sqlDataReader.Read())
				{
					PrivacyPolicyItem privacyPolicyItem = new PrivacyPolicyItem(this, sqlDataReader);
					hashtable[privacyPolicyItem.Id] = privacyPolicyItem;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1869049202u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error loading privacy policy objects: {0}.", ex);
				throw new PrivacyPolicyException(StringResourceManager.GetString("Exception_PrivacyPolicyManager_cs3"));
			}
			m_htPrivacyPolicy = hashtable;
		}
	}

	[Obsolete("This method uses outdated SRPSite.Properties and is no longer get used.")]
	internal DataSet GetDataSet()
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "privacy_getAllPolicy");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		DataSet dataSet = new DataSet();
		try
		{
			profileDatabaseSqlSession.Fill(dataSet, sqlCommand);
			PropertyCollection propertyCollection = new PropertyCollection(m_UserProfileApplicationProxy, m_PartitionID);
			dataSet.Tables[0].Columns.Add("PropertyName", typeof(string));
			dataSet.Tables[0].Columns.Add("DefaultItemSecurityString", typeof(string));
			dataSet.Tables[0].Columns.Add("PolicyString", typeof(string));
			dataSet.Tables[0].Columns.Add("IsItemSecurityOverridableString", typeof(string));
			foreach (DataRow row in dataSet.Tables[0].Rows)
			{
				if (row["ProfileSubtypeId"] == DBNull.Value || (int)row["ProfileSubtypeId"] != 1)
				{
					row.Delete();
					continue;
				}
				row["DefaultItemSecurityString"] = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetPublicOrPrivateLocalizedString((Privacy)row["DefaultItemSecurity"]);
				row["IsItemSecurityOverridableString"] = (((bool)row["IsItemSecurityOverridable"]) ? StringResourceManager.GetString("MultiForm_Yes_Text") : StringResourceManager.GetString("MultiForm_No_Text"));
				if (row["PropertyId"] != DBNull.Value)
				{
					row["PolicyString"] = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetPrivacyPolicyLocalizedStringForProperty((PrivacyPolicy)row["Policy"]);
					long propertyId = (long)row["PropertyId"];
					Property propertyById = propertyCollection.GetPropertyById(propertyId);
					if (propertyById != null && (propertyById.IsAdminEditable || propertyById.Name == "AccountName") && StringSupport.StringCompareInvariantCulture(propertyById.Type, "binary", ignoreCase: true) != 0)
					{
						row["PropertyName"] = propertyById.Name;
						row["GroupName"] = StringResourceManager.GetString("ProfileAdminMain_ProfPropTitle_Text");
						row["DisplayName"] = propertyById.DisplayName;
					}
					else
					{
						row.Delete();
					}
				}
				else
				{
					row["PolicyString"] = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetPrivacyPolicyLocalizedStringNonProperty((PrivacyPolicy)row["Policy"]);
				}
			}
			dataSet.AcceptChanges();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869049203u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error loading data set containing privacy policy objects: {0}.", ex);
			throw new PrivacyPolicyException(StringResourceManager.GetString("Exception_PrivacyPolicyManager_cs4"));
		}
		return dataSet;
	}
}
