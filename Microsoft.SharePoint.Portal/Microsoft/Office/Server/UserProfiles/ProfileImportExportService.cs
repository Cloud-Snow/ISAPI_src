using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Services;
using Microsoft.BusinessData.Infrastructure.Throttle;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.BusinessData.SystemSpecific;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles.ADImport;
using Microsoft.Office.Server.UserProfiles.Synchronization;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.SoapServer;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[WebService(Namespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService")]
[WebServiceBinding(ConformsTo = WsiProfiles.BasicProfile1_1)]
public class ProfileImportExportService : GenericService
{
	private const string strMultiValueSuffix = "(M)";

	private const string strReferenceSuffix = "(R)";

	private IMetadataCatalog metadataCatalog;

	private IMetadataCatalog MetadataCatalog
	{
		get
		{
			if (metadataCatalog == null)
			{
				metadataCatalog = BdcUtility.GetMetadataCatalog();
			}
			if (metadataCatalog != null)
			{
				OverrideThrottleRuleToMax(metadataCatalog);
			}
			return metadataCatalog;
		}
	}

	[WebMethod]
	public long InitializeProfileImportExportProcess()
	{
		try
		{
			UserProfileApplicationProxy applicationProxy = ProfileManagerInstance.GetApplicationProxy();
			using SqlCommand sqlCommand = new SqlCommand();
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add(new SqlParameter("@correlationId", ULS.CorrelationGet()));
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@ImportExportId", SqlDbType.BigInt);
			sqlParameter.Direction = ParameterDirection.Output;
			string dbSchema;
			SqlSession profileDatabaseSqlSession = applicationProxy.GetProfileDatabaseSqlSession(out dbSchema);
			sqlCommand.SetCommandText(dbSchema, "ImportExport_ImportStart");
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			return (long)sqlParameter.Value;
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(963010915u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error finalizing profile import: {0}.", ex);
			throw;
		}
	}

	[WebMethod]
	public void FinalizeProfileImportExportProcess(long importExportId)
	{
		try
		{
			UserProfileApplicationProxy applicationProxy = ProfileManagerInstance.GetApplicationProxy();
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.Parameters.Add(new SqlParameter("@correlationId", ULS.CorrelationGet()));
				sqlCommand.Parameters.Add(new SqlParameter("@importExportId", importExportId));
				string dbSchema;
				SqlSession profileDatabaseSqlSession = applicationProxy.GetProfileDatabaseSqlSession(out dbSchema);
				sqlCommand.SetCommandText(dbSchema, "ImportExport_ImportEnd");
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			int num = 0;
			while (true)
			{
				try
				{
					UserProfileApplication userProfileApplication = applicationProxy.UserProfileApplication;
					userProfileApplication.isInitialDataPopulated = true;
					userProfileApplication.StartPostImportProcessing = 1;
					userProfileApplication.Update();
					break;
				}
				catch (SPUpdatedConcurrencyException)
				{
					if (num >= 3)
					{
						throw;
					}
				}
				num = checked(num + 1);
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1668179765u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error finalizing profile import: {0}.", ex2);
			throw;
		}
	}

	[WebMethod]
	public string GetProfileImportClientMode()
	{
		UserProfileApplicationProxy applicationProxy = ProfileManagerInstance.GetApplicationProxy();
		UserProfileApplication userProfileApplication = applicationProxy.UserProfileApplication;
		if (userProfileApplication != null)
		{
			return userProfileApplication.GetProfileImportClientMode();
		}
		return string.Empty;
	}

	[WebMethod]
	public Guid[] GetPartitionIds()
	{
		UserProfileApplicationProxy applicationProxy = ProfileManagerInstance.GetApplicationProxy();
		return applicationProxy.PartitionIDs.ToArray();
	}

	[WebMethod]
	public ImportExportProperties[] GetImportProperties()
	{
		UserProfileApplicationProxy applicationProxy = ProfileManagerInstance.GetApplicationProxy();
		Hashtable hashtable = new Hashtable();
		using (DS.getRevertedSecurityContextIfUnderWebContext())
		{
			UserProfileConfigManager userProfileConfigManager = new UserProfileConfigManager(applicationProxy, SPServiceApplicationUtilities.DefaultPartitionId);
			Connection mossConnection = userProfileConfigManager.ConnectionManager.MossConnection;
			if (mossConnection == null)
			{
				return null;
			}
			List<ExportFlow> mAExportAttributeFlow = mossConnection.MAExportAttributeFlow;
			foreach (ExportFlow item in mAExportAttributeFlow)
			{
				string cDObjectType = item.CDObjectType;
				Hashtable hashtable2 = (Hashtable)hashtable[cDObjectType];
				if (hashtable2 == null)
				{
					hashtable2 = (Hashtable)(hashtable[cDObjectType] = new Hashtable());
					hashtable2.Add("domain", null);
				}
				foreach (ExportFlowAttributeMapping item2 in item.AttributeFlow)
				{
					string cDAttribute = item2.CDAttribute;
					hashtable2[cDAttribute] = null;
				}
			}
		}
		ImportExportProperties[] array = new ImportExportProperties[hashtable.Count];
		int num = 0;
		checked
		{
			foreach (DictionaryEntry item3 in hashtable)
			{
				ImportExportProperties importExportProperties = new ImportExportProperties();
				importExportProperties.TypeName = (string)item3.Key;
				Hashtable hashtable4 = (Hashtable)item3.Value;
				importExportProperties.Properties = new string[hashtable4.Count];
				int num2 = 0;
				foreach (string key in hashtable4.Keys)
				{
					importExportProperties.Properties[num2++] = key;
				}
				array[num++] = importExportProperties;
			}
			return array;
		}
	}

	[WebMethod]
	public ProfileChangeDataContainer RetrieveProfileChangeDataFull(long importExportId, string objectClass, string[] propertyList, long recordId, int pageSize, Guid partitionId)
	{
		List<ProfileChangeData> list = new List<ProfileChangeData>();
		UserProfileApplicationProxy applicationProxy = ProfileManagerInstance.GetApplicationProxy();
		ProfileManagerBase profileManager = ProfileManagerInstance.GetProfileManager(applicationProxy, objectClass, partitionId);
		string lastChangeToken = string.Empty;
		switch (objectClass)
		{
		case "organization":
		case "user":
			if (recordId == 0)
			{
				UserProfileChangeToken userProfileChangeToken = new UserProfileChangeToken(profileManager.UserProfileApplicationProxy, profileManager.PartitionID, (objectClass == "user") ? ProfileType.User : ProfileType.Organization);
				lastChangeToken = userProfileChangeToken.ToString();
			}
			break;
		default:
			return null;
		case "group":
		case "contact":
			break;
		}
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = applicationProxy.GetProfileDatabaseSqlSession(partitionId, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_EnumDNs");
			sqlCommand.Parameters.Add(new SqlParameter("@partitionID", partitionId));
			sqlCommand.Parameters.Add(new SqlParameter("@objectType", objectClass));
			sqlCommand.Parameters.Add(new SqlParameter("@beginID", recordId));
			sqlCommand.Parameters.Add(new SqlParameter("@pageSize", pageSize));
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			int ordinal = sqlDataReader.GetOrdinal("DN");
			int ordinal2 = sqlDataReader.GetOrdinal("RecordId");
			while (sqlDataReader.Read())
			{
				recordId = sqlDataReader.GetInt64(ordinal2);
				string dn = sqlDataReader.GetString(ordinal);
				ProfileChangeData profileChangeData = new ProfileChangeData(dn, objectClass, ChangeTypes.Add);
				if (string.Compare(objectClass, "contact", StringComparison.OrdinalIgnoreCase) == 0)
				{
					GetContactData(applicationProxy, partitionId, recordId, profileChangeData);
				}
				else
				{
					ProfileBase profileBase = null;
					try
					{
						profileBase = profileManager.GetProfile(recordId);
						if (profileBase != null)
						{
							profileChangeData.Initialize(profileBase, propertyList);
						}
					}
					catch (UserProfileException)
					{
					}
					catch (MembershipException)
					{
					}
					if (profileBase == null)
					{
						continue;
					}
				}
				list.Add(profileChangeData);
			}
		}
		ProfileChangeDataContainer profileChangeDataContainer = null;
		if (list.Count > 0)
		{
			profileChangeDataContainer = new ProfileChangeDataContainer();
			profileChangeDataContainer.LastChangeToken = lastChangeToken;
			profileChangeDataContainer.ProfileChangeData = list.ToArray();
			profileChangeDataContainer.LastId = recordId;
		}
		return profileChangeDataContainer;
	}

	[WebMethod]
	public ProfileChangeDataContainer RetrieveProfileChangeDataDelta(long importExportId, string objectClass, string[] propertyList, string changeToken, int pageSize, Guid partitionId)
	{
		if (objectClass != "user")
		{
			return null;
		}
		UserProfileApplicationProxy applicationProxy = ProfileManagerInstance.GetApplicationProxy();
		ProfileManagerBase profileManager = ProfileManagerInstance.GetProfileManager(applicationProxy, objectClass, partitionId);
		if (profileManager == null)
		{
			return null;
		}
		PropertyDataTypeCollection propertyDataTypes = PropertyDataTypeCollection.Get(applicationProxy, partitionId);
		CorePropertyManager coreProperties = ProfilePropertyManager.Get(applicationProxy, partitionId).GetCoreProperties();
		List<ProfileChangeData> list = new List<ProfileChangeData>();
		UserProfileChangeToken userProfileChangeToken = new UserProfileChangeToken(changeToken);
		ProfileChangeData profileChangeData = null;
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = applicationProxy.GetProfileDatabaseSqlSession(partitionId, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_EnumProfileChanges");
			sqlCommand.Parameters.Add(new SqlParameter("@partitionID", partitionId));
			sqlCommand.Parameters.Add(new SqlParameter("@objectType", objectClass));
			sqlCommand.Parameters.Add(new SqlParameter("@propertyIds", PackPropertyList(coreProperties, propertyList)));
			sqlCommand.Parameters.Add(new SqlParameter("@beginID", checked(userProfileChangeToken.EventId + 1)));
			sqlCommand.Parameters.Add(new SqlParameter("@pageSize", pageSize));
			SqlDataReader sqlDataReader = null;
			try
			{
				sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				int ordinal = sqlDataReader.GetOrdinal("EventId");
				int ordinal2 = sqlDataReader.GetOrdinal("EventTime");
				int ordinal3 = sqlDataReader.GetOrdinal("ChangeType");
				int ordinal4 = sqlDataReader.GetOrdinal("ObjectType");
				int ordinal5 = sqlDataReader.GetOrdinal("DN");
				int ordinal6 = sqlDataReader.GetOrdinal("ChangedPropertyId");
				int ordinal7 = sqlDataReader.GetOrdinal("NewValueData");
				while (sqlDataReader.Read())
				{
					userProfileChangeToken.EventId = sqlDataReader.GetInt64(ordinal);
					userProfileChangeToken.ChangeTime = sqlDataReader.GetDateTime(ordinal2);
					ChangeTypes changeTypes = (ChangeTypes)sqlDataReader[ordinal3];
					ObjectTypes objectTypes = (ObjectTypes)sqlDataReader[ordinal4];
					string text = sqlDataReader.GetString(ordinal5);
					if (profileChangeData != null && string.CompareOrdinal(profileChangeData.DistinguishedName, text) != 0)
					{
						profileChangeData = null;
					}
					if (!sqlDataReader.IsDBNull(ordinal6))
					{
						CoreProperty propertyById = coreProperties.GetPropertyById(sqlDataReader.GetInt64(ordinal6));
						string text2 = propertyById.Name;
						if (string.CompareOrdinal(text2, "SPS-SavedAccountName") == 0)
						{
							text2 = "UserName";
						}
						else if (string.CompareOrdinal(text2, "SPS-SavedSID") == 0)
						{
							text2 = "SID";
						}
						object obj = ConvertPropertyValue(propertyDataTypes, propertyById, UserProfileGlobal.GetSafeObject(sqlDataReader[ordinal7]));
						if (obj == null)
						{
							if (changeTypes == ChangeTypes.Modify)
							{
								changeTypes = ChangeTypes.Delete;
							}
							else if (changeTypes != ChangeTypes.Delete || !sqlDataReader.IsDBNull(ordinal7))
							{
								continue;
							}
						}
						PropertyChangeData propertyChangeData = null;
						if (profileChangeData != null)
						{
							propertyChangeData = profileChangeData.AddPropertyChangeData(text2, changeTypes);
						}
						if (propertyChangeData == null)
						{
							profileChangeData = new ProfileChangeData(text, objectClass, ChangeTypes.Modify);
							list.Add(profileChangeData);
							propertyChangeData = profileChangeData.AddPropertyChangeData(text2, changeTypes);
						}
						if (obj == null)
						{
							continue;
						}
						if (objectTypes == ObjectTypes.SingleValueProperty)
						{
							propertyChangeData.ValueCollection.Clear();
						}
						string text3;
						if ((text3 = text2) != null && text3 == "PictureURL")
						{
							string text4 = obj as string;
							if (!string.IsNullOrEmpty(text4) && text4.EndsWith("_MThumb.jpg", StringComparison.Ordinal))
							{
								obj = text4.Replace("_MThumb", "_LThumb");
							}
						}
						propertyChangeData.ValueCollection.Add(obj);
					}
					else
					{
						profileChangeData = new ProfileChangeData(text, objectClass, changeTypes);
						list.Add(profileChangeData);
						if (changeTypes == ChangeTypes.Add && objectTypes == ObjectTypes.OrganizationProfile)
						{
							profileChangeData.AddPropertyChangeData("UserProfile_GUID", ChangeTypes.Add).ValueCollection.Add(sqlDataReader["NewValueData"]);
						}
					}
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1717909817u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SQLException while populating ProfileChangeData from ProfileEventLog table: " + ex.ToString());
				throw;
			}
			finally
			{
				sqlDataReader?.Close();
			}
		}
		ProfileChangeDataContainer profileChangeDataContainer = null;
		if (list.Count > 0)
		{
			profileChangeDataContainer = new ProfileChangeDataContainer();
			profileChangeDataContainer.ProfileChangeData = list.ToArray();
			profileChangeDataContainer.LastChangeToken = userProfileChangeToken.ToString();
		}
		return profileChangeDataContainer;
	}

	[WebMethod]
	public ProfileChangeDataContainer RetrieveBDCProfileChangeData(string instanceName, string entityNameSpace, string entityName, string filterName, string mossJoinAttribute, string bdcJoinAttribute, string[] propertyList, long recordId, int pageSize, Guid partitionId)
	{
		List<ProfileChangeData> list = new List<ProfileChangeData>();
		UserProfileApplicationProxy applicationProxy = ProfileManagerInstance.GetApplicationProxy();
		ProfileManagerBase profileManager = ProfileManagerInstance.GetProfileManager(applicationProxy, "user", partitionId);
		if (profileManager == null)
		{
			return null;
		}
		long num = 0L;
		IEntity entity = null;
		ILobSystemInstance lobSystemInstance = null;
		IIdentifierCollection identifierCollection = null;
		Type identifierType = null;
		IFilterCollection filterCollection = null;
		FilterBase mossJoinfilter = null;
		try
		{
			entity = BdcUtility.GetEntity(MetadataCatalog, entityNameSpace, entityName);
			lobSystemInstance = BdcUtility.GetLobSystemInstance(MetadataCatalog, entityNameSpace, entityName, instanceName);
			if (string.IsNullOrEmpty(filterName))
			{
				identifierCollection = entity.GetIdentifiers();
				identifierType = identifierCollection[0].IdentifierType;
			}
			else
			{
				filterCollection = entity.GetDefaultFinderFilters();
				foreach (FilterBase item in filterCollection)
				{
					if (item.Name.Equals(filterName))
					{
						mossJoinfilter = item;
					}
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(73813u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception initializing BDC connection : {0}.", ex);
			throw;
		}
		IList<string> list2 = new List<string>();
		foreach (string text in propertyList)
		{
			if (text.EndsWith("(R)", StringComparison.CurrentCulture))
			{
				list2.Add(text);
			}
		}
		IDictionary<object, string> dictionary = ((list2.Count == 0) ? null : new Dictionary<object, string>());
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = applicationProxy.GetProfileDatabaseSqlSession(partitionId, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_EnumerateUsersForBDCImport");
			sqlCommand.Parameters.Add(new SqlParameter("@partitionID", partitionId));
			sqlCommand.Parameters.Add(new SqlParameter("@mossJoinAttribute", mossJoinAttribute));
			SqlParameter sqlParameter = new SqlParameter("@beginID", recordId);
			sqlCommand.Parameters.Add(sqlParameter);
			sqlCommand.Parameters.Add(new SqlParameter("@pageSize", pageSize));
			while (true)
			{
				bool flag = true;
				using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
				{
					int ordinal = sqlDataReader.GetOrdinal("DistinguishedName");
					int ordinal2 = sqlDataReader.GetOrdinal("DN");
					int ordinal3 = sqlDataReader.GetOrdinal("RecordId");
					int ordinal4 = sqlDataReader.GetOrdinal("MossJoinValue");
					while (sqlDataReader.Read())
					{
						flag = false;
						num = sqlDataReader.GetInt64(ordinal3);
						string text2 = sqlDataReader.GetString(ordinal2);
						string distinguishedName = sqlDataReader.GetString(ordinal);
						object value = sqlDataReader.GetValue(ordinal4);
						if (value == null)
						{
							continue;
						}
						if (dictionary != null && !dictionary.ContainsKey(value))
						{
							dictionary.Add(value, text2);
						}
						ProfileChangeData latestBDCData = GetLatestBDCData(text2, distinguishedName, entityName, propertyList, value, entity, lobSystemInstance, identifierType, filterCollection, mossJoinfilter, dictionary != null);
						if (latestBDCData != null)
						{
							list.Add(latestBDCData);
							if (list.Count >= pageSize)
							{
								flag = true;
								break;
							}
						}
					}
				}
				if (!flag)
				{
					sqlParameter.Value = checked(num + 1);
					continue;
				}
				break;
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(73814u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception getting user profiles : {0}.", ex2);
		}
		ProfileChangeDataContainer profileChangeDataContainer = null;
		if (list.Count > 0)
		{
			if (dictionary != null)
			{
				ResolveBDCReferences(applicationProxy, partitionId, mossJoinAttribute, list, list2, dictionary);
			}
			profileChangeDataContainer = new ProfileChangeDataContainer();
			profileChangeDataContainer.ProfileChangeData = list.ToArray();
			profileChangeDataContainer.LastId = num;
		}
		return profileChangeDataContainer;
	}

	private static void ResolveBDCReferences(UserProfileApplicationProxy upaProxy, Guid partitionId, string mossJoinAttribute, IEnumerable<ProfileChangeData> profileChangeDataCollection, IEnumerable<string> referenceProperties, IDictionary<object, string> attrToDN)
	{
		SqlParameter sqlParameter = null;
		SqlParameter sqlParameter2 = null;
		checked
		{
			foreach (ProfileChangeData item in profileChangeDataCollection)
			{
				foreach (string referenceProperty in referenceProperties)
				{
					PropertyChangeData propertyChangeData = item.GetPropertyChangeData(referenceProperty);
					if (propertyChangeData == null)
					{
						continue;
					}
					for (int i = 0; i < propertyChangeData.ValueCollection.Count; i++)
					{
						string value = null;
						if (!attrToDN.TryGetValue(propertyChangeData.ValueCollection[i], out value))
						{
							using SqlCommand sqlCommand = new SqlCommand();
							string dbSchema;
							SqlSession profileDatabaseSqlSession = upaProxy.GetProfileDatabaseSqlSession(partitionId, out dbSchema);
							sqlCommand.CommandType = CommandType.StoredProcedure;
							sqlCommand.SetCommandText(dbSchema, "ImportExport_GetUserByPropertyValue");
							sqlCommand.Parameters.Add(new SqlParameter("@partitionID", partitionId));
							sqlCommand.Parameters.Add(new SqlParameter("@mossJoinAttribute", mossJoinAttribute));
							sqlParameter = new SqlParameter("@propertyVal", SqlDbType.Variant);
							sqlCommand.Parameters.Add(sqlParameter);
							sqlParameter2 = new SqlParameter("@distinguishedName", SqlDbType.NVarChar, 2048);
							sqlParameter2.Direction = ParameterDirection.Output;
							sqlCommand.Parameters.Add(sqlParameter2);
							sqlParameter.Value = propertyChangeData.ValueCollection[i];
							try
							{
								profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
								if (sqlParameter2.Value != DBNull.Value)
								{
									value = (string)sqlParameter2.Value;
								}
								attrToDN.Add(propertyChangeData.ValueCollection[i], value);
							}
							catch (SqlException ex)
							{
								ULS.SendTraceTag(1061407u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception resolving BDC reference properties: {0}.", ex);
							}
						}
						if (string.IsNullOrEmpty(value))
						{
							propertyChangeData.ValueCollection.RemoveAt(i);
							i--;
							if (propertyChangeData.ValueCollection.Count == 0)
							{
								item.RemovePropertyChangeData(referenceProperty);
							}
						}
						else
						{
							propertyChangeData.ValueCollection[i] = value;
						}
					}
				}
			}
		}
	}

	private static ProfileChangeData GetLatestBDCData(string dn, string distinguishedName, string entityName, string[] propertyList, object mossJoinAttributeValue, IEntity entity, ILobSystemInstance lobSystemInstance, Type identifierType, IFilterCollection filters, FilterBase mossJoinfilter, bool includeEmptyOnes)
	{
		try
		{
			ProfileChangeData profileChangeData = new ProfileChangeData();
			bool flag = false;
			if (mossJoinfilter == null)
			{
				Identity identity = new Identity(Convert.ChangeType(mossJoinAttributeValue, identifierType, CultureInfo.CurrentCulture));
				try
				{
					IEntityInstance entityInstance = entity.FindSpecific(identity, lobSystemInstance);
					if (entityInstance != null)
					{
						importProperties(entityInstance, profileChangeData, propertyList, fFirstMatch: true);
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1698248298u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling FindSpecific : {0}.", ex);
					flag = true;
				}
			}
			else
			{
				string text = mossJoinAttributeValue as string;
				if (!string.IsNullOrEmpty(text))
				{
					SetFilterValue(mossJoinfilter, text);
				}
				try
				{
					using IEntityInstanceEnumerator entityInstanceEnumerator = entity.FindFiltered(filters, lobSystemInstance);
					if (entityInstanceEnumerator != null)
					{
						bool fFirstMatch = true;
						while (entityInstanceEnumerator.MoveNext())
						{
							importProperties(entityInstanceEnumerator.Current, profileChangeData, propertyList, fFirstMatch);
							fFirstMatch = false;
						}
					}
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1735668578u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error adding FindFiltered results to the profileInstanceEnumerator : {0}.", ex2);
					flag = true;
				}
			}
			if (!flag && (includeEmptyOnes || profileChangeData.HasPropertyChanges))
			{
				profileChangeData.ChangeType = ChangeTypes.Add;
				profileChangeData.DistinguishedName = dn;
				profileChangeData.ObjectClass = entityName;
				PropertyChangeData propertyChangeData = profileChangeData.AddPropertyChangeData("SPS-DistinguishedName", ChangeTypes.None);
				propertyChangeData.ValueCollection.Add(distinguishedName);
				return profileChangeData;
			}
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(1735668579u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception getting data from BDC : {0}.", ex3);
		}
		return null;
	}

	private static void importProperties(IEntityInstance profileEntityInstance, ProfileChangeData profileChangeEntry, string[] propertyList, bool fFirstMatch)
	{
		if (profileEntityInstance == null)
		{
			return;
		}
		checked
		{
			foreach (string text in propertyList)
			{
				bool flag = false;
				if (text.Equals("SPS-DistinguishedName"))
				{
					continue;
				}
				string text2 = text;
				if (text2.EndsWith("(M)", StringComparison.CurrentCulture))
				{
					text2 = text.Substring(0, text.Length - "(M)".Length);
					flag = true;
				}
				else if (text2.EndsWith("(R)", StringComparison.CurrentCulture))
				{
					text2 = text.Substring(0, text.Length - "(R)".Length);
				}
				try
				{
					object obj = profileEntityInstance[text2];
					if (obj == null)
					{
						continue;
					}
					PropertyChangeData propertyChangeData = profileChangeEntry.AddPropertyChangeData(text, ChangeTypes.Add);
					if (flag)
					{
						if (propertyChangeData.ValueCollection.Count != 0 && !fFirstMatch)
						{
							propertyChangeData.ValueCollection.Add(obj);
							continue;
						}
						propertyChangeData.ValueCollection.Clear();
						propertyChangeData.ValueCollection.Add(obj);
					}
					else if (propertyChangeData.ValueCollection.Count == 0 || fFirstMatch)
					{
						propertyChangeData.ValueCollection.Clear();
						propertyChangeData.ValueCollection.Add(obj);
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1698248299u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling importProperties : {0}.", ex);
				}
			}
		}
	}

	private static void SetFilterValue(FilterBase filter, string sValue)
	{
		if (!(filter is IUserInputFilter { ValueCount: <=1 } userInputFilter))
		{
			return;
		}
		if (filter is WildcardFilter wildcardFilter)
		{
			wildcardFilter.Value = sValue;
			return;
		}
		Type valueType = userInputFilter.GetValueType();
		if (!(userInputFilter is ComparisonFilter comparisonFilter))
		{
			return;
		}
		try
		{
			comparisonFilter.Value = StringUtils.ChangeType(sValue, valueType, CultureInfo.CurrentCulture);
		}
		catch (InvalidCastException ex)
		{
			ULS.SendTraceTag(1698248300u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling SetFilterValue: {0}.", ex);
		}
		catch (FormatException ex2)
		{
			ULS.SendTraceTag(1698248301u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling SetFilterValue: {0}.", ex2);
		}
		catch (OverflowException ex3)
		{
			ULS.SendTraceTag(1698248302u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling SetFilterValue: {0}.", ex3);
		}
	}

	[WebMethod]
	public bool UpdateWithProfileChangeData(long importExportId, ProfileChangeData[] profileChangeData)
	{
		if (profileChangeData == null)
		{
			throw new ArgumentNullException("profileChangeData");
		}
		UserProfileApplicationProxy upaProxy = ProfileManagerInstance.GetApplicationProxy();
		UserProfileApplication upa = upaProxy.UserProfileApplication;
		UserProfileADImportMappingCollection userProfileADImportMappingCollection = null;
		bool fADImport = upa.NoILMUsed;
		int countAdds = 0;
		int countDeletes = 0;
		int countUpdates = 0;
		Guid guid = Guid.Empty;
		if (fADImport)
		{
			userProfileADImportMappingCollection = new UserProfileADImportMappingCollection(upa);
			ProfileChangeData[] array = profileChangeData;
			foreach (ProfileChangeData profileChangeData2 in array)
			{
				if (profileChangeData2 == null)
				{
					continue;
				}
				PropertyChangeData propertyChangeData = profileChangeData2.GetPropertyChangeData("DCId");
				if (propertyChangeData != null && propertyChangeData.ValueCollection.Count != 0)
				{
					guid = (Guid)propertyChangeData.ValueCollection[0];
					if (guid != Guid.Empty)
					{
						break;
					}
				}
			}
		}
		Dictionary<Guid, string> failedItemIds = new Dictionary<Guid, string>();
		List<Guid> addedItemIds = new List<Guid>();
		List<Guid> modifiedItemIds = new List<Guid>();
		bool ret = true;
		ParallelOptions parallelOptions = new ParallelOptions();
		parallelOptions.MaxDegreeOfParallelism = upa.ProfileImportThreadCount;
		bool partitionAwareImport = UserProfileGlobal.IsFlightEnabled(ExpFeatureId.PartitionAwareProfileImport);
		int num = 0;
		using (new UserProfileApplicationProxyAdminCheckScope(upaProxy))
		{
			while (num < profileChangeData.Length)
			{
				int toExclusiveIndex = GetToExclusiveIndex(profileChangeData, num);
				Parallel.For(num, toExclusiveIndex, parallelOptions, delegate(int idx)
				{
					ProfileChangeData profileChangeData3 = profileChangeData[idx];
					try
					{
						if (profileChangeData3 != null)
						{
							string objectType = profileChangeData3.ObjectClass;
							Guid unifiedGroupId = Guid.Empty;
							Guid partitionId;
							long recordId;
							if (partitionAwareImport)
							{
								if (!TryGetPartitionIdFromDN(upaProxy, profileChangeData3, out partitionId) || partitionId == Guid.Empty)
								{
									ULS.SendTraceTag(8245520u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileImportExportService.UpdateWithProfileChangeData: No partitionId found for import of object (DN: {0}, ProfileIdentifier: {1})", profileChangeData3.DistinguishedName, profileChangeData3.ProfileIdentifier);
									lock (failedItemIds)
									{
										if (!failedItemIds.ContainsKey(profileChangeData3.ObjectGuid))
										{
											failedItemIds.Add(profileChangeData3.ObjectGuid, "Unable to determine PartitionID");
										}
										return;
									}
								}
								profileChangeData3.RemovePropertyChangeData("TenantDN");
								ULS.SendTraceTag(8245521u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ProfileImportExportService.UpdateWithProfileChangeData: Found partitionId {2} for import of object (DN: {0}, ProfileIdentifier: {1})", profileChangeData3.DistinguishedName, profileChangeData3.ProfileIdentifier, partitionId);
								if (fADImport && ADImportShouldProcessUnifiedGroupChanges(upa))
								{
									GetProfileIdsFromDNInPartition(upaProxy, partitionId, profileChangeData3.DistinguishedName, ref objectType, out recordId, out unifiedGroupId);
								}
								else
								{
									GetProfileIdFromDNInPartition(upaProxy, partitionId, profileChangeData3.DistinguishedName, ref objectType, out recordId);
								}
							}
							else if (fADImport && ADImportShouldProcessUnifiedGroupChanges(upa))
							{
								GetProfileIdsFromDN(upaProxy, profileChangeData3.DistinguishedName, ref objectType, out partitionId, out recordId, out unifiedGroupId);
							}
							else
							{
								GetProfileIdFromDN(upaProxy, profileChangeData3.DistinguishedName, ref objectType, out partitionId, out recordId);
							}
							ChangeTypes changeType = profileChangeData3.ChangeType;
							profileChangeData3.ObjectClass = objectType;
							if (recordId <= 0)
							{
								if (profileChangeData3.ChangeType == ChangeTypes.Delete)
								{
									DeleteStagedLinks(upaProxy, partitionId, profileChangeData3.DistinguishedName);
									if (fADImport)
									{
										if (unifiedGroupId != Guid.Empty)
										{
											ADImportProcessDeleteForUnifiedGroup(upaProxy, unifiedGroupId, partitionId);
										}
										lock (addedItemIds)
										{
											addedItemIds.Add(profileChangeData3.ObjectGuid);
											return;
										}
									}
									return;
								}
								if (profileChangeData3.ChangeType == ChangeTypes.Modify)
								{
									if (fADImport)
									{
										bool flag = true;
										if (unifiedGroupId != Guid.Empty && ADImportShouldProcessUnifiedGroupChanges(upa))
										{
											ULS.SendTraceTag(4855775u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Modify: No regular group present, not adding unified group {0} to retry table", unifiedGroupId);
											flag = false;
										}
										if (flag)
										{
											string text = "ProfileImportExportService.UpdateWithProfileChangeData: Object to be modified, '" + profileChangeData3.DistinguishedName + " (" + profileChangeData3.ProfileIdentifier + ")'- is missing. Logging error to force retry as an add.";
											ULS.SendTraceTag(1083530u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, text);
											lock (failedItemIds)
											{
												if (!failedItemIds.ContainsKey(profileChangeData3.ObjectGuid))
												{
													failedItemIds.Add(profileChangeData3.ObjectGuid, text);
												}
											}
										}
										lock (addedItemIds)
										{
											addedItemIds.Add(profileChangeData3.ObjectGuid);
										}
										if (flag)
										{
											lock (modifiedItemIds)
											{
												modifiedItemIds.Add(profileChangeData3.ObjectGuid);
												return;
											}
										}
									}
									else
									{
										ret = false;
									}
									return;
								}
								if (!partitionAwareImport && (!TryGetPartitionIdFromDN(upaProxy, profileChangeData3, out partitionId) || partitionId == Guid.Empty))
								{
									ULS.SendTraceTag(1668179766u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileImportExportService.UpdateWithProfileChangeData: No partitionId found on import of object [{0}] [{1}]", profileChangeData3.DistinguishedName, profileChangeData3.ProfileIdentifier);
									return;
								}
							}
							ProfileSubtypePropertyManager profileSubtypeProperties = ProfilePropertyManager.Get(upaProxy, partitionId).GetProfileSubtypeProperties("UserProfile");
							if (!(profileChangeData3.ObjectClass == "contact"))
							{
								try
								{
									ULS.SendTraceTag(1664641146u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ProfileImportExportService.UpdateWithProfileChangeData: Begin {0} {1}", profileChangeData3.ChangeType, profileChangeData3.ProfileIdentifier);
									ProfileManagerBase profileManager = ProfileManagerInstance.GetProfileManager(upaProxy, profileChangeData3.ObjectClass, partitionId);
									ProfileBase profileBase = null;
									if (recordId > 0)
									{
										try
										{
											profileBase = profileManager.GetProfile(recordId);
											if (profileBase != null && profileChangeData3.ChangeType == ChangeTypes.Add)
											{
												profileChangeData3.ChangeType = ChangeTypes.Modify;
											}
										}
										catch (MemberGroupNotFoundException)
										{
											ULS.SendTraceTag(1731229047u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileImportExportService.UpdateWithProfileChangeData: found a DN for a non-existent group {0}.", profileChangeData3.DistinguishedName);
										}
										catch (UserNotFoundException)
										{
											ULS.SendTraceTag(1083531u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileImportExportService.UpdateWithProfileChangeData:  found a DN for a non-existent user {0}.", profileChangeData3.DistinguishedName);
										}
									}
									switch (profileChangeData3.ChangeType)
									{
									case ChangeTypes.Add:
									{
										Interlocked.Increment(ref countAdds);
										Hashtable properties2 = profileChangeData3.RetrieveProperties(profileSubtypeProperties);
										if (!fADImport || !IsUnifiedGroup(profileChangeData3, properties2) || !ADImportProcessAddForUnifiedGroup(upaProxy, partitionId, profileChangeData3, properties2))
										{
											try
											{
												if (ObjectIsPlaceholder(properties2))
												{
													string text3 = $"IsPlaceholderObject is true. Skipping profile (AccountName '{profileChangeData3.ProfileIdentifier}').";
													ULS.SendTraceTag(6334080u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, text3);
													throw new ProfileCreationIgnoredException(text3);
												}
												profileBase = profileManager.CreateProfileWithBulkProperties(importExportId, profileChangeData3.ProfileIdentifier, properties2);
											}
											catch (ProfileCreationIgnoredException)
											{
												profileBase = null;
												string output = "ProfileImportExportService.UpdateWithProfileChangeData: Profile creation skipped for object with DN = '" + profileChangeData3.DistinguishedName + "': profile must be created outside of the import pipeline.";
												ULS.SendTraceTag(2420899u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, output);
												if (upaProxy.UserProfileApplication.ActiveDirectoryImportClearFilteredUserCreationsFromRetries)
												{
													ULS.SendTraceTag(3979086u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ActiveDirectoryImportClearFilteredUserCreationsFromRetries = true, profile creation skipped and entry cleared from failed items for object with DN = '{0}'", profileChangeData3.DistinguishedName);
													break;
												}
												return;
											}
											profileBase.BulkPropertiesUpdate(importExportId, properties2, profileChangeData3.ProfileIdentifier);
											AddDNLookupTable(upaProxy, partitionId, profileBase.RecordId, profileChangeData3.ObjectClass, profileChangeData3.DistinguishedName);
										}
										break;
									}
									case ChangeTypes.Delete:
										Interlocked.Increment(ref countDeletes);
										if (profileBase != null)
										{
											profileBase.RemoveProfile(importExportId);
										}
										else
										{
											DeleteDNLookupTable(upaProxy, partitionId, recordId, profileChangeData3.ObjectClass);
										}
										if (fADImport && unifiedGroupId != Guid.Empty)
										{
											ADImportProcessDeleteForUnifiedGroup(upaProxy, unifiedGroupId, partitionId);
										}
										break;
									case ChangeTypes.Modify:
										Interlocked.Increment(ref countUpdates);
										if (fADImport)
										{
											if (changeType == ChangeTypes.Add && IsUnifiedGroup(profileChangeData3, profileSubtypeProperties))
											{
												ULS.SendTraceTag(4855776u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Modify: Incoming change is unified group ADD. Processing as ADD");
												Hashtable properties = profileChangeData3.RetrieveProperties(profileSubtypeProperties);
												ADImportProcessAddForUnifiedGroup(upaProxy, partitionId, profileChangeData3, properties);
											}
											if (unifiedGroupId != Guid.Empty && profileBase == null && ADImportShouldProcessUnifiedGroupChanges(upa))
											{
												ULS.SendTraceTag(4855777u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "No regular group present, ignoring unified group {0} MODIFY", unifiedGroupId);
												break;
											}
										}
										if (profileBase == null)
										{
											DeleteDNLookupTable(upaProxy, partitionId, recordId, profileChangeData3.ObjectClass);
											if (fADImport)
											{
												string text2 = "ProfileImportExportService.UpdateWithProfileChangeData: Object to be modified, '" + profileChangeData3.DistinguishedName + " (" + profileChangeData3.ProfileIdentifier + ")', - is missing. Logging error to force retry as an add.";
												ULS.SendTraceTag(1083532u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, text2);
												lock (failedItemIds)
												{
													if (!failedItemIds.ContainsKey(profileChangeData3.ObjectGuid))
													{
														failedItemIds.Add(profileChangeData3.ObjectGuid, text2);
													}
													return;
												}
											}
											ret = false;
											return;
										}
										profileBase.BulkPropertiesUpdate(importExportId, profileChangeData3.RetrieveProperties(profileSubtypeProperties), profileChangeData3.ProfileIdentifier);
										break;
									default:
										throw new NotSupportedException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(Microsoft.SharePoint.Portal.WebControls.LocStringId.Exception_ProfileImportExportService_asmx_cs01));
									}
									lock (addedItemIds)
									{
										addedItemIds.Add(profileChangeData3.ObjectGuid);
									}
									if (changeType == ChangeTypes.Modify)
									{
										lock (modifiedItemIds)
										{
											modifiedItemIds.Add(profileChangeData3.ObjectGuid);
											return;
										}
									}
									return;
								}
								catch (PropertyNotDefinedException ex8)
								{
									ULS.SendTraceTag(1764781171u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ProfileImportExportService.UpdateWithProfileChangeData: Property not defined for user {0} - {1}. ", profileChangeData3.DistinguishedName, ex8.Message);
									return;
								}
								finally
								{
									ULS.SendTraceTag(1664641328u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ProfileImportExportService.UpdateWithProfileChangeData: End {0} {1}", profileChangeData3.ChangeType, profileChangeData3.ProfileIdentifier);
								}
							}
							if (profileChangeData3.ChangeType == ChangeTypes.Delete)
							{
								DeleteContact(upaProxy, partitionId, recordId);
							}
							else
							{
								string distinguishedName = null;
								PropertyChangeData propertyChangeData2 = profileChangeData3.GetPropertyChangeData("SPS-DistinguishedName");
								if (propertyChangeData2 != null && propertyChangeData2.ChangeType != ChangeTypes.Delete && propertyChangeData2.ValueCollection.Count > 0)
								{
									distinguishedName = (string)propertyChangeData2.ValueCollection[0];
								}
								string preferredName = null;
								PropertyChangeData propertyChangeData3 = profileChangeData3.GetPropertyChangeData("PreferredName");
								if (propertyChangeData3 != null && propertyChangeData3.ChangeType != ChangeTypes.Delete && propertyChangeData3.ValueCollection.Count > 0)
								{
									preferredName = (string)propertyChangeData3.ValueCollection[0];
								}
								string sourceObjectDN = null;
								PropertyChangeData propertyChangeData4 = profileChangeData3.GetPropertyChangeData("SPS-SourceObjectDN");
								if (propertyChangeData4 != null && propertyChangeData4.ChangeType != ChangeTypes.Delete && propertyChangeData4.ValueCollection.Count > 0)
								{
									sourceObjectDN = (string)propertyChangeData4.ValueCollection[0];
								}
								if (!UpdateContact(upaProxy, partitionId, recordId, profileChangeData3.DistinguishedName, distinguishedName, profileChangeData3.ProfileIdentifier, sourceObjectDN, preferredName))
								{
									if (fADImport)
									{
										string text4 = "ProfileImportExportService.UpdateWithProfileChangeData: Object to be modified, '" + profileChangeData3.DistinguishedName + "', - is missing. Logging error to force retry as an add.";
										ULS.SendTraceTag(1439562u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, text4);
										lock (failedItemIds)
										{
											if (!failedItemIds.ContainsKey(profileChangeData3.ObjectGuid))
											{
												failedItemIds.Add(profileChangeData3.ObjectGuid, text4);
											}
											return;
										}
									}
									ret = false;
								}
							}
						}
					}
					catch (Exception ex9)
					{
						if (fADImport)
						{
							ULS.SendTraceTag(1083533u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileImportExportService.UpdateWithProfileChangeData: Uncaught exception for object '{0} ({1})' - {2}. ", profileChangeData3.DistinguishedName, profileChangeData3.ProfileIdentifier, ex9.ToString());
							lock (failedItemIds)
							{
								if (!failedItemIds.ContainsKey(profileChangeData3.ObjectGuid))
								{
									failedItemIds.Add(profileChangeData3.ObjectGuid, ex9.ToString());
								}
								return;
							}
						}
						throw;
					}
				});
				if (ret)
				{
					num = toExclusiveIndex;
					continue;
				}
				break;
			}
		}
		if (fADImport)
		{
			if (failedItemIds.Count > 0)
			{
				try
				{
					UserProfileADImportFailedItems.Add(upa, guid, fOUFiltered: false, failedItemIds, isMultiTenant: true);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1083534u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileImportExportService.UpdateWithProfileChangeData: call to UserProfileADImportFailedItems.Add() failed: {0}", ex.ToString());
					throw;
				}
			}
			List<Guid> list = null;
			if (addedItemIds.Count > 0)
			{
				try
				{
					list = UserProfileADImportFailedItems.Remove(upa, guid, addedItemIds, modifiedItemIds.Count > 0);
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1083535u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileImportExportService.UpdateWithProfileChangeData: call to UserProfileADImportFailedItems.Remove() failed: {0}", ex2.ToString());
					throw;
				}
			}
			Dictionary<Guid, string> dictionary = new Dictionary<Guid, string>();
			if (modifiedItemIds.Count > 0 && list != null && list.Count > 0)
			{
				foreach (Guid item in list)
				{
					if (modifiedItemIds.Contains(item))
					{
						dictionary.Add(item, string.Empty);
					}
				}
				if (dictionary.Count > 0)
				{
					try
					{
						UserProfileADImportFailedItems.Add(upa, guid, fOUFiltered: false, dictionary, isMultiTenant: true);
					}
					catch (Exception ex3)
					{
						ULS.SendTraceTag(1409489u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileImportExportService.UpdateWithProfileChangeData: second call to UserProfileADImportFailedItems.Add() failed: {0}", ex3.ToString());
						throw;
					}
				}
			}
			try
			{
				userProfileADImportMappingCollection[guid]?.AddProfileExportItems(addedItemIds, failedItemIds, countAdds, countDeletes, countUpdates);
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(1083536u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileImportExportService.UpdateWithProfileChangeData: call to UserProfileADImportMap.SetLastItems() failed: {0}", ex4.ToString());
				throw;
			}
		}
		return ret;
	}

	private static bool ObjectIsPlaceholder(Hashtable properties)
	{
		if (!(properties["SPO-IsPlaceholder"] is IList<object> { Count: 1 } list) || !(list[0] is bool))
		{
			return false;
		}
		return (bool)list[0];
	}

	private static int GetToExclusiveIndex(ProfileChangeData[] profileChangeData, int startIdx)
	{
		bool flag = true;
		ISet<string> set = new HashSet<string>();
		int i;
		for (i = startIdx; i < profileChangeData.Length; i = checked(i + 1))
		{
			ProfileChangeData profileChangeData2 = profileChangeData[i];
			if (!set.Add(profileChangeData2.DistinguishedName))
			{
				break;
			}
			if (profileChangeData2.ChangeType == ChangeTypes.Delete)
			{
				if (!flag)
				{
					break;
				}
			}
			else
			{
				if (!flag)
				{
					continue;
				}
				if (profileChangeData2.ChangeType == ChangeTypes.Modify)
				{
					PropertyChangeData[] propertyChanges = profileChangeData2.PropertyChanges;
					foreach (PropertyChangeData propertyChangeData in propertyChanges)
					{
						if (propertyChangeData.ChangeType != ChangeTypes.Delete)
						{
							flag = false;
							break;
						}
					}
				}
				else
				{
					flag = false;
				}
				if (!flag && i > startIdx)
				{
					break;
				}
			}
		}
		return i;
	}

	private static string PackPropertyList(CorePropertyManager coreProperties, string[] propertyList)
	{
		if (propertyList == null)
		{
			throw new ArgumentNullException("propertyList");
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (string text in propertyList)
		{
			if (string.IsNullOrEmpty(text) || string.CompareOrdinal(text, "domain") == 0)
			{
				continue;
			}
			string text2 = text;
			if (string.CompareOrdinal(text2, "UserName") == 0)
			{
				text2 = "SPS-SavedAccountName";
			}
			else if (string.CompareOrdinal(text2, "SID") == 0)
			{
				text2 = "SPS-SavedSID";
			}
			try
			{
				CoreProperty propertyByName = coreProperties.GetPropertyByName(text2);
				if (propertyByName == null)
				{
					ULS.SendTraceTag(1718513208u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "This property was requested for delta import but doesn't exist: {0}.", text2);
					continue;
				}
				stringBuilder.Append(propertyByName.PropertyID);
			}
			catch (PropertyNotDefinedException)
			{
				ULS.SendTraceTag(1718760822u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "This property was requested for delta import but doesn't exist: {0}.", text2);
				continue;
			}
			if (stringBuilder.Length > 4000)
			{
				throw new ArgumentException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(Microsoft.SharePoint.Portal.WebControls.LocStringId.Exception_ProfileImportExportService_asmx_cs02), "propertyList");
			}
			stringBuilder.Append(';');
		}
		if (stringBuilder.Length == 0)
		{
			throw new ArgumentException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(Microsoft.SharePoint.Portal.WebControls.LocStringId.Exception_ProfileImportExportService_asmx_cs03), "propertyList");
		}
		stringBuilder.Remove(checked(stringBuilder.Length - 1), 1);
		return stringBuilder.ToString();
	}

	private static object ConvertPropertyValue(PropertyDataTypeCollection propertyDataTypes, CoreProperty prop, object value)
	{
		if (value == null)
		{
			return null;
		}
		if (prop.IsTaxonomic)
		{
			TermSet termSet = prop.TermSet;
			if (termSet == null)
			{
				termSet = prop.UserProfileApplicationProxy.GetTaxonomySession(prop.PartitionID).DefaultKeywordsTermStore.KeywordsTermSet;
			}
			return termSet?.GetTerm((Guid)value)?.Name;
		}
		PropertyDataType propertyDataType = propertyDataTypes[prop.Type];
		if (propertyDataType.IsPerson)
		{
			return ProfileChangeData.GetDNFromAccountName(prop.UserProfileApplicationProxy, prop.PartitionID, value.ToString());
		}
		return value;
	}

	private static bool TryGetPartitionIdFromDN(UserProfileApplicationProxy upaProxy, ProfileChangeData profileChangeData, out Guid partitionId)
	{
		if (!upaProxy.IsHosted)
		{
			partitionId = SPServiceApplicationUtilities.DefaultPartitionId;
			ULS.SendTraceTag(8245522u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "TryGetPartitionIdFromDN(UPAProxy AppID {0}): UPA Proxy is not hosted, so returning default partition ID {1}.", upaProxy.AppID, partitionId);
			return true;
		}
		ULS.SendTraceTag(8245523u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "TryGetPartitionIdFromDN(UPAProxy AppID {0}): UPA Proxy is hosted, will attempt to parse OU from profile change data and determine the partition ID from it.", upaProxy.AppID);
		string text = string.Empty;
		string[] array = new string[2] { "SPS-DistinguishedName", "TenantDN" };
		foreach (string text2 in array)
		{
			ULS.SendTraceTag(8245524u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "TryGetPartitionIdFromDN(UPAProxy AppID {0}): Parsing OU from '{1}'.", upaProxy.AppID, text2);
			PropertyChangeData propertyChangeData = profileChangeData.GetPropertyChangeData(text2);
			if (propertyChangeData == null || propertyChangeData.Values == null || propertyChangeData.Values.Length == 0 || propertyChangeData.Values[0] == null)
			{
				ULS.SendTraceTag(8245525u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "TryGetPartitionIdFromDN(UPAProxy AppID {0}): Property change data did not contain '{1}' or it had no or null value.", upaProxy.AppID, text2);
				continue;
			}
			string text3 = (string)propertyChangeData.Values[0];
			ULS.SendTraceTag(8245526u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "TryGetPartitionIdFromDN(UPAProxy AppID {0}): Property change data contains value for '{1}': '{2}'.", upaProxy.AppID, text2, text3);
			Match match = UserProfileGlobal.regExForUnescapedOU.Match(text3);
			if (match.Success)
			{
				text = match.Groups[1].Value;
				ULS.SendTraceTag(8245527u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "TryGetPartitionIdFromDN(UPAProxy AppID {0}): Successfully parsed OU: '{1}'.", upaProxy.AppID, text);
			}
			else
			{
				ULS.SendTraceTag(8245528u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "TryGetPartitionIdFromDN(UPAProxy AppID {0}): Property value not in a supported format, unable to parse out OU.", upaProxy.AppID);
			}
			if (!string.IsNullOrEmpty(text))
			{
				break;
			}
		}
		if (!string.IsNullOrEmpty(text) && upaProxy.TryGetPartitionIDFromSynchronizationOU(text, out partitionId))
		{
			ULS.SendTraceTag(8245529u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "TryGetPartitionIdFromDN(UPAProxy AppID {0}): Returning partition ID '{1}'.", upaProxy.AppID, partitionId);
			return true;
		}
		ULS.SendTraceTag(8245530u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "TryGetPartitionIdFromDN(UPAProxy AppID {0}): Failed to determine partition ID. Returning empty ID.", upaProxy.AppID);
		partitionId = Guid.Empty;
		return false;
	}

	private static void GetProfileIdFromDN(UserProfileApplicationProxy upaProxy, string distinguishedName, ref string objectType, out Guid partitionId, out long recordId)
	{
		partitionId = Guid.Empty;
		recordId = 0L;
		foreach (SqlSessionSchemaPair profileDatabaseSqlSession in upaProxy.GetProfileDatabaseSqlSessions())
		{
			using SqlCommand sqlCommand = new SqlCommand();
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(profileDatabaseSqlSession.SchemaName, "profile_GetRecordIdFromDN");
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@DistinguishedName", SqlDbType.NVarChar, 2048).Value = distinguishedName;
			SqlParameter sqlParameter = new SqlParameter("@partitionID", SqlDbType.UniqueIdentifier);
			sqlParameter.Direction = ParameterDirection.Output;
			sqlCommand.Parameters.Add(sqlParameter);
			SqlParameter sqlParameter2 = new SqlParameter("@recordId", SqlDbType.BigInt);
			sqlParameter2.Direction = ParameterDirection.Output;
			sqlCommand.Parameters.Add(sqlParameter2);
			SqlParameter sqlParameter3 = new SqlParameter("@objectType", SqlDbType.NVarChar, 20);
			sqlParameter3.Direction = ParameterDirection.Output;
			sqlCommand.Parameters.Add(sqlParameter3);
			try
			{
				profileDatabaseSqlSession.Session.ExecuteNonQuery(sqlCommand);
				recordId = (long)sqlParameter2.Value;
				if (recordId <= 0)
				{
					continue;
				}
				string text = (string)sqlParameter3.Value;
				if (!string.IsNullOrEmpty(objectType))
				{
					if (string.Compare(objectType, text, StringComparison.OrdinalIgnoreCase) != 0)
					{
						throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetString("Exception_UserProfileManager_cs23"), new object[1] { objectType }));
					}
				}
				else
				{
					objectType = text;
				}
				partitionId = (Guid)sqlParameter.Value;
				break;
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1405729u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "GetProfileIdFromDN Exception: {0}", ex);
				throw new UserProfileException(Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetString("Exception_UserProfileManager_cs21"));
			}
		}
	}

	private static void GetProfileIdFromDNInPartition(UserProfileApplicationProxy upaProxy, Guid partitionId, string distinguishedName, ref string objectType, out long recordId)
	{
		string dbSchema;
		SqlSession profileDatabaseSqlSession = upaProxy.GetProfileDatabaseSqlSession(partitionId, out dbSchema);
		using SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetRecordIdFromDNInPartition");
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@DistinguishedName", SqlDbType.NVarChar, 2048).Value = distinguishedName;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionId;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@recordId", SqlDbType.BigInt);
		sqlParameter.Direction = ParameterDirection.Output;
		SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@objectType", SqlDbType.NVarChar, 20);
		sqlParameter2.Direction = ParameterDirection.Output;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			if (sqlParameter.Value == DBNull.Value)
			{
				recordId = 0L;
			}
			else
			{
				recordId = (long)sqlParameter.Value;
				if (recordId <= 0)
				{
					recordId = 0L;
				}
			}
			if (recordId <= 0)
			{
				return;
			}
			string text = (string)sqlParameter2.Value;
			if (!string.IsNullOrEmpty(objectType))
			{
				if (!string.Equals(objectType, text, StringComparison.OrdinalIgnoreCase))
				{
					throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetString("Exception_UserProfileManager_cs23"), new object[1] { objectType }));
				}
			}
			else
			{
				objectType = text;
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(8245531u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "GetProfileIdFromDNInPartition Exception: {0}", ex);
			throw new UserProfileException(Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetString("Exception_UserProfileManager_cs21"));
		}
	}

	private static void AddDNLookupTable(UserProfileApplicationProxy upaProxy, Guid partitionID, long recordId, string objectType, string distinguishedName)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@DistinguishedName", SqlDbType.NVarChar, 2048).Value = distinguishedName;
		sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = recordId;
		sqlCommand.Parameters.Add("@ObjectType", SqlDbType.NVarChar, 20).Value = objectType;
		try
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = upaProxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
			sqlCommand.SetCommandText(dbSchema, upaProxy.ImportExportPostProcessingPerfEnabled ? "Import_AddDNLookupEntry" : "profile_AddDNLookupEntry");
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Number == 2627)
			{
				throw new InvalidOperationException("More than one DN specified for the same profile.");
			}
			ULS.SendTraceTag(1451410u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AddDNLookupTable() Exception: {0}", ex);
			throw new UserProfileException(Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetString("Exception_UserProfileManager_cs20"));
		}
	}

	private static void DeleteDNLookupTable(UserProfileApplicationProxy upaProxy, Guid partitionID, long recordId, string objectType)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = upaProxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_DeleteDNLookupEntry");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = recordId;
		sqlCommand.Parameters.Add("@ObjectType", SqlDbType.NVarChar, 20).Value = objectType;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1451411u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "DeleteDNLookupTable() Exception: {0}", ex);
			throw new UserProfileException(Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetString("Exception_UserProfileManager_cs20"));
		}
	}

	private static void DeleteStagedLinks(UserProfileApplicationProxy upaProxy, Guid partitionId, string distinguishedName)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@DistinguishedName", SqlDbType.NVarChar, 400).Value = distinguishedName;
		string dbSchema;
		SqlSession profileDatabaseSqlSession = upaProxy.GetProfileDatabaseSqlSession(partitionId, out dbSchema);
		sqlCommand.SetCommandText(dbSchema, "ImportExport_DeleteStagedLinks");
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1451412u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "DeleteStagedLinks() Exception: {0}", ex);
			throw new UserProfileException(Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetString("Exception_UserProfileManager_cs20"));
		}
	}

	private static void GetContactData(UserProfileApplicationProxy upaProxy, Guid partitionId, long contactId, ProfileChangeData profileChangeEntry)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = upaProxy.GetProfileDatabaseSqlSession(partitionId, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetContactEntry");
		sqlCommand.Parameters.Add(new SqlParameter("@partitionID", partitionId));
		sqlCommand.Parameters.Add(new SqlParameter("@ContactID", contactId));
		using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
		int ordinal = sqlDataReader.GetOrdinal("ProfileID");
		int ordinal2 = sqlDataReader.GetOrdinal("SourceObjectDN");
		int ordinal3 = sqlDataReader.GetOrdinal("PreferredName");
		int ordinal4 = sqlDataReader.GetOrdinal("DN");
		if (!sqlDataReader.Read())
		{
			return;
		}
		if (!sqlDataReader.IsDBNull(ordinal4))
		{
			PropertyChangeData propertyChangeData = profileChangeEntry.AddPropertyChangeData("SPS-DistinguishedName", ChangeTypes.Add);
			propertyChangeData.ValueCollection.Add(sqlDataReader.GetString(ordinal4));
		}
		if (!sqlDataReader.IsDBNull(ordinal))
		{
			string text = sqlDataReader.GetString(ordinal);
			string domainFromAccountName = ProfileChangeData.GetDomainFromAccountName(text);
			PropertyChangeData propertyChangeData;
			if (!string.IsNullOrEmpty(domainFromAccountName))
			{
				propertyChangeData = profileChangeEntry.AddPropertyChangeData("domain", ChangeTypes.Add);
				propertyChangeData.ValueCollection.Add(domainFromAccountName);
				text = text.Substring(checked(domainFromAccountName.Length + 1));
			}
			propertyChangeData = profileChangeEntry.AddPropertyChangeData("UserName", ChangeTypes.Add);
			propertyChangeData.ValueCollection.Add(text);
		}
		if (!sqlDataReader.IsDBNull(ordinal2))
		{
			PropertyChangeData propertyChangeData = profileChangeEntry.AddPropertyChangeData("SPS-SourceObjectDN", ChangeTypes.Add);
			propertyChangeData.ValueCollection.Add(sqlDataReader.GetString(ordinal2));
		}
		if (!sqlDataReader.IsDBNull(ordinal3))
		{
			PropertyChangeData propertyChangeData = profileChangeEntry.AddPropertyChangeData("PreferredName", ChangeTypes.Add);
			propertyChangeData.ValueCollection.Add(sqlDataReader.GetString(ordinal3));
		}
	}

	private static bool UpdateContact(UserProfileApplicationProxy upaProxy, Guid partitionId, long contactID, string DN, string distinguishedName, string profileId, string sourceObjectDN, string preferredName)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = upaProxy.GetProfileDatabaseSqlSession(partitionId, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_UpdateDNContactEntry");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionId;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		if (contactID > 0)
		{
			sqlCommand.Parameters.Add("@contactID", SqlDbType.BigInt).Value = contactID;
		}
		else
		{
			sqlCommand.Parameters.Add("@DN", SqlDbType.NVarChar, 2048).Value = DN;
		}
		if (!string.IsNullOrEmpty(profileId))
		{
			sqlCommand.Parameters.Add("@ProfileId", SqlDbType.NVarChar, 400).Value = profileId;
		}
		if (!string.IsNullOrEmpty(distinguishedName))
		{
			sqlCommand.Parameters.Add("@DistinguishedName", SqlDbType.NVarChar, 2048).Value = distinguishedName;
		}
		if (!string.IsNullOrEmpty(sourceObjectDN))
		{
			sqlCommand.Parameters.Add("@SourceObjectDN", SqlDbType.NVarChar, 2048).Value = sourceObjectDN;
		}
		if (!string.IsNullOrEmpty(preferredName))
		{
			sqlCommand.Parameters.Add("@PreferredName", SqlDbType.NVarChar, 256).Value = preferredName;
		}
		SqlParameter sqlParameter = new SqlParameter("@RETURN_VALUE", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add(sqlParameter);
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			return (int)sqlParameter.Value switch
			{
				0 => true, 
				2 => false, 
				-2 => throw new InvalidOperationException("More than one DN specified for the same profile."), 
				_ => throw new InvalidOperationException(), 
			};
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1439563u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager.UpdateDNLookupTable() Exception: {0}", ex);
			throw new UserProfileException(Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetString("Exception_UserProfileManager_cs20"));
		}
	}

	private static void DeleteContact(UserProfileApplicationProxy upaProxy, Guid partitionId, long contactID)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = upaProxy.GetProfileDatabaseSqlSession(partitionId, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_DeleteContactEntry");
		sqlCommand.Parameters.Add(new SqlParameter("@partitionID", partitionId));
		sqlCommand.Parameters.Add(new SqlParameter("@contactID", contactID));
		profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
	}

	private static void OverrideThrottleRuleToMax(IMetadataCatalog catalog)
	{
		if (catalog != null)
		{
			ILoadController loadController = catalog.GetLoadController();
			OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.Database, ThrottleType.Items);
			OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.Database, ThrottleType.Timeout);
			OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.WebService, ThrottleType.Size);
			OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.WebService, ThrottleType.Timeout);
			OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.Wcf, ThrottleType.Size);
			OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.Wcf, ThrottleType.Timeout);
			OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.Global, ThrottleType.Connections);
			OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.Custom, ThrottleType.Items);
			OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.Custom, ThrottleType.Size);
			OverrideThrottleRuleToMaxInThrottleScope(loadController, ThrottleScope.Custom, ThrottleType.Connections);
		}
	}

	private static void OverrideThrottleRuleToMaxInThrottleScope(ILoadController loadController, ThrottleScope throttleScope, ThrottleType throttleType)
	{
		if (loadController.IsThrottleRuleEnabled(throttleScope, throttleType))
		{
			int throttleRuleMax = loadController.GetThrottleRuleMax(throttleScope, throttleType);
			loadController.OverrideThrottleRuleDefault(throttleScope, throttleType, throttleRuleMax);
		}
	}

	private static bool ADImportProcessAddForUnifiedGroup(UserProfileApplicationProxy upaProxy, Guid partitionId, ProfileChangeData profile, Hashtable properties)
	{
		using (new SPMonitoredScope("ADImportProcessAddForUnifiedGroup", 1000u))
		{
			if (!IsUnifiedGroup(properties))
			{
				return false;
			}
			Guid groupId = GetGroupId(properties);
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("ADImportProcessAddForUnifiedGroup", TaggingUtilities.ReserveTag(6333057u), TaggingUtilities.ReserveTag(6333058u), TaggingUtilities.ReserveTag(6333059u), SPLogType.Diagnostic, new Dictionary<string, object> { { "GroupId", groupId } });
			try
			{
				UserProfileApplication userProfileApplication = upaProxy.UserProfileApplication;
				if (userProfileApplication.ADImportFilterOutNewUnifiedGroups)
				{
					ULS.SendTraceTag(4855778u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ADImportProcessAddForUnifiedGroup: ignoring unified group {0}.", profile.DistinguishedName);
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6333060u), "ADImportProcessAddForUnifiedGroup: ignoring unified group " + profile.DistinguishedName, new Dictionary<string, object> { { "GroupId", groupId } });
					return true;
				}
				if (userProfileApplication.ADImportProcessNewUnifiedGroupForFederatedDirectory)
				{
					ULS.SendTraceTag(4855779u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ADImportProcessAddForUnifiedGroup: adding as unified group {0}.", profile.DistinguishedName);
					CreateUnifiedGroup(upaProxy, partitionId, profile.ObjectGuid, properties);
					sPReliabilityMonitor.Success(new Dictionary<string, object> { { "GroupId", groupId } });
					return true;
				}
				ULS.SendTraceTag(4855808u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ADImportProcessAddForUnifiedGroup: adding unified group as regular group {0}.", profile.DistinguishedName);
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6333061u), "ADImportProcessAddForUnifiedGroup: adding unified group as regular group " + profile.DistinguishedName, new Dictionary<string, object> { { "GroupId", groupId } });
				return false;
			}
			catch (Exception ex)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6333062u), ex, new Dictionary<string, object> { { "GroupId", groupId } });
				throw;
			}
		}
	}

	private static void ADImportProcessDeleteForUnifiedGroup(UserProfileApplicationProxy upaProxy, Guid groupId, Guid partitionId)
	{
		using (new SPMonitoredScope("ADImportDeleteUnifiedGroup", 1000u))
		{
			UserProfileApplication userProfileApplication = upaProxy.UserProfileApplication;
			if (ADImportShouldProcessUnifiedGroupChanges(userProfileApplication))
			{
				ULS.SendTraceTag(4855809u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ADImportProcessDeleteForUnifiedGroup: deleting unified group {0}.", groupId);
				DeleteUnifiedGroupIfExists(upaProxy, groupId, partitionId);
			}
			else
			{
				ULS.SendTraceTag(4855810u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ADImportProcessDeleteForUnifiedGroup: not deleting unified group {0}.", groupId);
			}
		}
	}

	private static bool IsUnifiedGroup(ProfileChangeData profile, ProfileSubtypePropertyManager userSubtypeProperties)
	{
		bool result = false;
		if (string.Equals(profile.ObjectClass, "group", StringComparison.OrdinalIgnoreCase))
		{
			Hashtable properties = profile.RetrieveProperties(userSubtypeProperties);
			result = IsUnifiedGroup(properties);
		}
		return result;
	}

	private static bool IsUnifiedGroup(ProfileChangeData profile, Hashtable properties)
	{
		bool result = false;
		if (string.Equals(profile.ObjectClass, "group", StringComparison.OrdinalIgnoreCase))
		{
			result = IsUnifiedGroup(properties);
		}
		return result;
	}

	private static bool IsUnifiedGroup(Hashtable properties)
	{
		bool result = false;
		if (properties != null && properties.ContainsKey("IsUnifiedGroup") && properties["IsUnifiedGroup"] is IList<object> { Count: >0 } list)
		{
			result = (bool)list[0];
		}
		return result;
	}

	private static Guid GetGroupId(Hashtable properties)
	{
		Guid result = Guid.Empty;
		if (properties != null && properties.Contains("msOnline-ObjectID") && properties["msOnline-ObjectID"] != null)
		{
			List<object> list = (List<object>)properties["msOnline-ObjectID"];
			if (list.Count > 0)
			{
				result = (Guid)list[0];
			}
			else
			{
				ULS.SendTraceTag(4855812u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error extracting MSOnlineObjectId from properties");
			}
		}
		return result;
	}

	private static bool ADImportShouldProcessUnifiedGroupChanges(UserProfileApplication upa)
	{
		bool flag = false;
		if (!upa.ADImportFilterOutNewUnifiedGroups && (upa.ADImportProcessNewUnifiedGroupForFederatedDirectory || upa.ADImportProcessChangedUnifiedGroupForFederatedDirectory))
		{
			flag = true;
		}
		ULS.SendTraceTag(4855811u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ADImportShouldProcessUnifiedGroupChanges: returning {0}", flag);
		return flag;
	}

	private static void CreateUnifiedGroup(UserProfileApplicationProxy upaProxy, Guid partitionId, Guid localDirectoryObjectId, Hashtable properties)
	{
		Guid groupId = GetGroupId(properties);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("CreateUnifiedGroup", TaggingUtilities.ReserveTag(6333063u), TaggingUtilities.ReserveTag(6333064u), TaggingUtilities.ReserveTag(6333065u), SPLogType.Diagnostic, new Dictionary<string, object> { { "GroupId", groupId } });
		try
		{
			ULS.SendTraceTag(4855813u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Creating unified group with id {0}, localDirectoryObjectId {1}", groupId, localDirectoryObjectId);
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				bool flag = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.FederatedDirectoryGenericDirectoryObjectQueue);
				string commandText = ((!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvForGroups) || !VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase1) || !VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase2)) ? (flag ? "UpdateUnifiedGroupWithQueue" : "UpdateUnifiedGroup") : (flag ? "UpdateUnifiedGroupWithQueueNoProvision" : "UpdateUnifiedGroupNoProvision"));
				string dbSchema;
				SqlSession profileDatabaseSqlSession = upaProxy.GetProfileDatabaseSqlSession(partitionId, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, commandText);
				sqlCommand.Parameters.Add("@PartitionId", SqlDbType.UniqueIdentifier).Value = partitionId;
				sqlCommand.Parameters.Add("@Id", SqlDbType.UniqueIdentifier).Value = groupId;
				sqlCommand.Parameters.Add("@LocalDirectoryObjectId ", SqlDbType.UniqueIdentifier).Value = localDirectoryObjectId;
				sqlCommand.Parameters.Add("@SiteAction ", SqlDbType.TinyInt).Value = 0;
				sqlCommand.Parameters.Add("@Version", SqlDbType.Timestamp).Value = DBNull.Value;
				sqlCommand.Parameters.Add("@NewVersion", SqlDbType.Timestamp).Value = DBNull.Value;
				sqlCommand.Parameters.Add("@LastModifiedTime", SqlDbType.DateTime).Value = DBNull.Value;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				sqlCommand.Parameters.Add("@Source", SqlDbType.Bit).Value = 1;
				SqlParameter sqlParameter = new SqlParameter("@ReturnValue", SqlDbType.Int);
				sqlParameter.Direction = ParameterDirection.Output;
				sqlCommand.Parameters.Add(sqlParameter);
				if (flag)
				{
					DataTable dataTable = new DataTable();
					dataTable.Locale = CultureInfo.InvariantCulture;
					dataTable.Columns.Add("Name", typeof(string));
					dataTable.Columns.Add("ValueType", typeof(string));
					dataTable.Columns.Add("Value", typeof(string));
					SqlParameter sqlParameter2 = sqlCommand.Parameters.AddWithValue("@Values", dataTable);
					sqlParameter2.SqlDbType = SqlDbType.Structured;
				}
				else
				{
					sqlCommand.Parameters.Add("@SiteUrl ", SqlDbType.NVarChar).Value = DBNull.Value;
					sqlCommand.Parameters.Add("@DocumentsUrl", SqlDbType.NVarChar).Value = DBNull.Value;
				}
				try
				{
					profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
					int num = (int)sqlParameter.Value;
					if (num < 0)
					{
						string text = string.Format(CultureInfo.InvariantCulture, "Error creating unified group with id {0} localDirectoryObjectId {1}: stored procedure return code of {2}.", new object[3] { groupId, localDirectoryObjectId, num });
						ULS.SendTraceTag(4855814u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text);
						throw new InvalidOperationException(text);
					}
				}
				catch (SqlException ex)
				{
					ULS.SendTraceTag(4855815u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error creating Group with id {0} localDirectoryObjectId {1}: Error {2}.", groupId, localDirectoryObjectId, ex.ToString());
					throw;
				}
			}
			sPReliabilityMonitor.Success(new Dictionary<string, object> { { "GroupId", groupId } });
			ULS.SendTraceTag(4855816u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Successfully created unified group with id {0} localDirectoryObjectId {1}", groupId, localDirectoryObjectId);
		}
		catch (Exception ex2)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6333066u), ex2, new Dictionary<string, object> { { "GroupId", groupId } });
			throw;
		}
	}

	private static void DeleteUnifiedGroupIfExists(UserProfileApplicationProxy upaProxy, Guid groupId, Guid partitionId)
	{
		ULS.SendTraceTag(4855817u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Trying to delete unified group '{0}'", groupId);
		using SqlCommand sqlCommand = new SqlCommand();
		string commandText = (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.FederatedDirectoryGenericDirectoryObjectQueue) ? "RemoveUnifiedGroupWithQueue" : "RemoveUnifiedGroup");
		string dbSchema;
		SqlSession profileDatabaseSqlSession = upaProxy.GetProfileDatabaseSqlSession(partitionId, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, commandText);
		sqlCommand.Parameters.Add("@PartitionId", SqlDbType.UniqueIdentifier).Value = partitionId;
		sqlCommand.Parameters.Add("@Id", SqlDbType.UniqueIdentifier).Value = groupId;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		SqlParameter sqlParameter = new SqlParameter("@ReturnValue", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add(sqlParameter);
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			int num = (int)sqlParameter.Value;
			if (num < 0)
			{
				string text = string.Format(CultureInfo.InvariantCulture, "Error deleting unified group {0}: stored procedure return code of {1}.", new object[2] { groupId, num });
				ULS.SendTraceTag(4855818u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text);
				throw new InvalidOperationException(text);
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(4855819u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error deleting Group {0}: Error {1}.", groupId, ex.ToString());
			throw;
		}
	}

	private static void GetProfileIdsFromDN(UserProfileApplicationProxy upaProxy, string distinguishedName, ref string objectType, out Guid partitionId, out long recordId, out Guid unifiedGroupId)
	{
		using (new SPMonitoredScope("GetProfileIdsFromDN", 2000u))
		{
			partitionId = Guid.Empty;
			recordId = 0L;
			unifiedGroupId = Guid.Empty;
			foreach (SqlSessionSchemaPair profileDatabaseSqlSession in upaProxy.GetProfileDatabaseSqlSessions())
			{
				using SqlCommand sqlCommand = new SqlCommand();
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(profileDatabaseSqlSession.SchemaName, "GetProfileIdentifiersFromDN");
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				sqlCommand.Parameters.Add("@DistinguishedName", SqlDbType.NVarChar, 2048).Value = distinguishedName;
				SqlParameter sqlParameter = new SqlParameter("@partitionID", SqlDbType.UniqueIdentifier);
				sqlParameter.Direction = ParameterDirection.Output;
				sqlCommand.Parameters.Add(sqlParameter);
				SqlParameter sqlParameter2 = new SqlParameter("@recordId", SqlDbType.BigInt);
				sqlParameter2.Direction = ParameterDirection.Output;
				sqlCommand.Parameters.Add(sqlParameter2);
				SqlParameter sqlParameter3 = new SqlParameter("@unifiedGroupId", SqlDbType.UniqueIdentifier);
				sqlParameter3.Direction = ParameterDirection.Output;
				sqlCommand.Parameters.Add(sqlParameter3);
				SqlParameter sqlParameter4 = new SqlParameter("@objectType", SqlDbType.NVarChar, 20);
				sqlParameter4.Direction = ParameterDirection.Output;
				sqlCommand.Parameters.Add(sqlParameter4);
				try
				{
					profileDatabaseSqlSession.Session.ExecuteNonQuery(sqlCommand);
					recordId = (long)sqlParameter2.Value;
					if (recordId <= 0)
					{
						recordId = 0L;
					}
					if (sqlParameter3.Value == DBNull.Value)
					{
						unifiedGroupId = Guid.Empty;
					}
					else
					{
						unifiedGroupId = (Guid)sqlParameter3.Value;
						ULS.SendTraceTag(4855820u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetProfileIdsFromDN Retrieved id {0} for unified group {1}", unifiedGroupId, distinguishedName);
					}
					if (recordId <= 0 && !(unifiedGroupId != Guid.Empty))
					{
						continue;
					}
					string text = (string)sqlParameter4.Value;
					if (!string.IsNullOrEmpty(objectType))
					{
						if (string.Compare(objectType, text, StringComparison.OrdinalIgnoreCase) != 0)
						{
							throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetString("Exception_UserProfileManager_cs23"), new object[1] { objectType }));
						}
					}
					else
					{
						objectType = text;
					}
					partitionId = (Guid)sqlParameter.Value;
					break;
				}
				catch (SqlException ex)
				{
					ULS.SendTraceTag(4855821u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "GetProfileIdsFromDN Exception: {0}", ex);
					throw new UserProfileException(Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetString("Exception_UserProfileManager_cs21"));
				}
			}
		}
	}

	private static void GetProfileIdsFromDNInPartition(UserProfileApplicationProxy upaProxy, Guid partitionId, string distinguishedName, ref string objectType, out long recordId, out Guid unifiedGroupId)
	{
		using (new SPMonitoredScope("GetProfileIdsFromDNInPartition", 2000u))
		{
			recordId = 0L;
			unifiedGroupId = Guid.Empty;
			string dbSchema;
			SqlSession profileDatabaseSqlSession = upaProxy.GetProfileDatabaseSqlSession(partitionId, out dbSchema);
			using SqlCommand sqlCommand = new SqlCommand();
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "GetProfileIdentifiersFromDNInPartition");
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@DistinguishedName", SqlDbType.NVarChar, 2048).Value = distinguishedName;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionId;
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@recordId", SqlDbType.BigInt);
			sqlParameter.Direction = ParameterDirection.Output;
			SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@unifiedGroupId", SqlDbType.UniqueIdentifier);
			sqlParameter2.Direction = ParameterDirection.Output;
			SqlParameter sqlParameter3 = sqlCommand.Parameters.Add("@objectType", SqlDbType.NVarChar, 20);
			sqlParameter3.Direction = ParameterDirection.Output;
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
				if (sqlParameter.Value == DBNull.Value)
				{
					recordId = 0L;
				}
				else
				{
					recordId = (long)sqlParameter.Value;
					if (recordId <= 0)
					{
						recordId = 0L;
					}
				}
				if (sqlParameter2.Value == DBNull.Value)
				{
					unifiedGroupId = Guid.Empty;
				}
				else
				{
					unifiedGroupId = (Guid)sqlParameter2.Value;
					ULS.SendTraceTag(8245532u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetProfileIdsFromDNInPartition Retrieved id {0} for unified group {1}", unifiedGroupId, distinguishedName);
				}
				if (recordId <= 0 && !(unifiedGroupId != Guid.Empty))
				{
					return;
				}
				string text = (string)sqlParameter3.Value;
				if (!string.IsNullOrEmpty(objectType))
				{
					if (!string.Equals(objectType, text, StringComparison.OrdinalIgnoreCase))
					{
						throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetString("Exception_UserProfileManager_cs23"), new object[1] { objectType }));
					}
				}
				else
				{
					objectType = text;
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(8245533u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "GetProfileIdsFromDNInPartition Exception: {0}", ex);
				throw new UserProfileException(Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetString("Exception_UserProfileManager_cs21"));
			}
		}
	}
}
