using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles.Synchronization;
using Microsoft.Office.Server.Utilities;
using Microsoft.ResourceManagement.WebServices;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a connection to a line-of-business (LOB) data store.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class BusinessDataCatalogConnection : Connection
{
	private string systemName = string.Empty;

	private string entityName = string.Empty;

	private string filterName = string.Empty;

	private string entityNamespace = string.Empty;

	private string profilePropertyName = string.Empty;

	private string mappedAttribute = string.Empty;

	private List<DSMLAttribute> attributeList = new List<DSMLAttribute>();

	internal override string DisplayNamePrefix => "MOSSBDC-";

	/// <summary>Gets or sets the name of the external line-of-business system to which you are connecting.</summary>
	public string SystemName
	{
		get
		{
			return systemName;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				throw new InvalidValueException(StringResourceManager.GetString("Exception_DataSource_cs7"));
			}
			if (value.Length > 250)
			{
				throw new InvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_DataSource_cs8"), new object[1] { 250 }));
			}
			systemName = value.Trim();
			base.Changed = true;
		}
	}

	public string MappedAttribute
	{
		get
		{
			return mappedAttribute;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				throw new InvalidValueException(StringResourceManager.GetString("Exception_DataSource_cs7"));
			}
			if (value.Length > 250)
			{
				throw new InvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_DataSource_cs8"), new object[1] { 250 }));
			}
			mappedAttribute = value.Trim();
			base.Changed = true;
		}
	}

	/// <summary>Gets or sets the name of the connection entity.</summary>
	public string EntityName
	{
		get
		{
			return entityName;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				throw new InvalidValueException(StringResourceManager.GetString("Exception_DataSource_cs9"));
			}
			if (value.Length > 250)
			{
				throw new InvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_DataSource_cs10"), new object[1] { 250 }));
			}
			entityName = value.Trim();
			base.Changed = true;
		}
	}

	/// <summary>Gets or sets the namespace to which the connection entity belongs.</summary>
	public string EntityNamespace
	{
		get
		{
			return entityNamespace;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				throw new InvalidValueException(StringResourceManager.GetString("Exception_DataSource_cs43"));
			}
			if (value.Length > 250)
			{
				throw new InvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_DataSource_cs44"), new object[1] { 250 }));
			}
			entityNamespace = value.Trim();
			base.Changed = true;
		}
	}

	/// <summary>Gets or sets the name attribute of the Microsoft Business Connectivity Services (BCS) connection's filter.</summary>
	public string FilterName
	{
		get
		{
			return filterName;
		}
		set
		{
			if (value == null)
			{
				throw new InvalidValueException(StringResourceManager.GetString("Exception_DataSource_cs11"));
			}
			if (value.Length > 250)
			{
				throw new InvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_DataSource_cs12"), new object[1] { 250 }));
			}
			filterName = value.Trim();
			base.Changed = true;
		}
	}

	/// <summary>Gets or sets the name of the profile property that is used as the join field for this connection.</summary>
	public string ProfilePropertyName
	{
		get
		{
			return profilePropertyName;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				throw new InvalidValueException(StringResourceManager.GetString("Exception_DataSource_cs13"));
			}
			if (value.Length > 50)
			{
				throw new InvalidValueException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_DataSource_cs15"), new object[1] { 50 }));
			}
			string text = value.Trim();
			profilePropertyName = text;
			base.Changed = true;
		}
	}

	internal BusinessDataCatalogConnection(ConnectionManager ds, MAConfiguration maConfiguration)
		: base(ds, ConnectionType.BusinessDataCatalog, maConfiguration)
	{
		LDIFXMAConfiguration lDIFXMAConfiguration = new LDIFXMAConfiguration(((ResourceManager)maConfiguration).ResourceIdentifier.GetGuid());
		LDIFXMAPrivateConfiguration lDIFXConfiguration = lDIFXMAConfiguration.LDIFXConfiguration;
		if (lDIFXConfiguration != null)
		{
			Dictionary<string, string> parameterAttributes = lDIFXConfiguration.ParameterAttributes;
			if (parameterAttributes.ContainsKey("InstanceName"))
			{
				SystemName = parameterAttributes["InstanceName"];
			}
			if (parameterAttributes.ContainsKey("EntityNameSpace"))
			{
				EntityNamespace = parameterAttributes["EntityNameSpace"];
			}
			if (parameterAttributes.ContainsKey("MossJoinAttribute"))
			{
				ProfilePropertyName = parameterAttributes["MossJoinAttribute"];
			}
			if (parameterAttributes.ContainsKey("FilterName"))
			{
				FilterName = parameterAttributes["FilterName"];
			}
			if (parameterAttributes.ContainsKey("BDCJoinAttribute"))
			{
				MappedAttribute = parameterAttributes["BDCJoinAttribute"];
			}
			if (lDIFXConfiguration.ObjectClassDefinitionList.Count > 0)
			{
				EntityName = lDIFXConfiguration.ObjectClassDefinitionList[0].Cd_Name;
			}
		}
	}

	internal BusinessDataCatalogConnection(ConnectionManager ds, string displayName, string systemName, string entityName, string entityNamespace, string profilePropertyName, string mappedPropertyAttributeName, List<DSMLAttribute> attributeList)
		: this(ds, displayName, systemName, entityName, entityNamespace, profilePropertyName, string.Empty, mappedPropertyAttributeName, attributeList)
	{
	}

	internal BusinessDataCatalogConnection(ConnectionManager ds, string displayName, string systemName, string entityName, string entityNamespace, string profilePropertyName, string filterName, string mappedPropertyAttributeName, List<DSMLAttribute> attributeList)
		: base(ds, ConnectionType.BusinessDataCatalog, displayName)
	{
		SystemName = systemName;
		EntityName = entityName;
		EntityNamespace = entityNamespace;
		ProfilePropertyName = profilePropertyName;
		FilterName = filterName;
		MappedAttribute = mappedPropertyAttributeName;
		this.attributeList = attributeList;
	}

	private void CreateUpdateBdcMa(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy)
	{
		string text = userProfileApplicationProxy.UserProfileApplication.ApplicationPool.ProcessAccount.LookupName();
		if (SPClaimProviderManager.IsEncodedClaim(text))
		{
			SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(text);
			text = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.EnsureWindowsLegacyAndClaimsEquivalence(text);
			SPOriginalIssuers.GetIssuerType(sPClaim.OriginalIssuer);
		}
		string extensibleMAPassword = SPSecureString.ToString(userProfileApplicationProxy.UserProfileApplication.ILMPassword.SecureStringValue);
		string userName = text.Substring(checked(text.IndexOf('\\') + 1));
		string text2 = "<dsml:dsml xmlns:dsml=\"http://www.dsml.org/DSML\" xmlns:ms-dsml=\"http://www.microsoft.com/MMS/DSML\"><dsml:directory-schema ms-dsml:no-objectclass-validation=\"true\"></dsml:directory-schema></dsml:dsml>";
		LDIFXMAConfiguration lDIFXMAConfiguration = null;
		bool flag = true;
		if (originalMaConfiguration == null)
		{
			lDIFXMAConfiguration = (LDIFXMAConfiguration)(originalMaConfiguration = new LDIFXMAConfiguration(fInSeperateProcess: false));
		}
		else
		{
			lDIFXMAConfiguration = new LDIFXMAConfiguration(((ResourceManager)originalMaConfiguration).ResourceIdentifier.GetGuid());
			flag = false;
		}
		if (lDIFXMAConfiguration == null)
		{
			return;
		}
		MAPartition mAPartition = null;
		DSML dSML;
		if (flag)
		{
			((ResourceManager)lDIFXMAConfiguration)["DisplayName"].Value = "MOSSBDC-" + base.DisplayName;
			lDIFXMAConfiguration.MaListName = (string)((ResourceManager)lDIFXMAConfiguration)["DisplayName"].Value;
			((ResourceManager)lDIFXMAConfiguration)["SyncConfig-provisioning-cleanup"].Value = "<action>make-explicit-disconnector</action>";
			lDIFXMAConfiguration.ExtensibleMAPassword = extensibleMAPassword;
			((ResourceManager)lDIFXMAConfiguration)["SyncConfig-schema"].Value = text2;
			List<MAPartition> list = new List<MAPartition>();
			mAPartition = new MAPartition();
			mAPartition.Name = "default";
			mAPartition.Selected = true;
			mAPartition.FilterObjectClasses.Add(EntityName);
			mAPartition.ID = Guid.NewGuid();
			list.Add(mAPartition);
			lDIFXMAConfiguration.MaPartitionData = list;
			dSML = DSML.Deserialize(text2);
		}
		else
		{
			mAPartition = lDIFXMAConfiguration.MaPartitionData[0];
			dSML = DSML.Deserialize(lDIFXMAConfiguration.Schema);
		}
		LDIFXMAPrivateConfiguration lDIFXMAPrivateConfiguration = CreateBDCMaPrivateConfiguration(userProfileApplicationProxy, userName, mAPartition.ID, lDIFXMAConfiguration, flag);
		ObjectClassDefinition objectClassDefinition;
		DSMLObject dSMLObject;
		if (flag)
		{
			objectClassDefinition = new ObjectClassDefinition(EntityName);
			dSMLObject = new DSMLObject();
			dSMLObject.Name = EntityName;
			dSMLObject.ID = dSMLObject.Name;
			lDIFXMAPrivateConfiguration.ObjectAttributeDefinitionList = new List<ObjectAttributeDefinition>();
		}
		else
		{
			objectClassDefinition = lDIFXMAPrivateConfiguration.ObjectClassDefinitionList[0];
			dSMLObject = dSML.ObjectDefinitions[0];
		}
		if (flag)
		{
			dSML.ObjectDefinitions.Add(dSMLObject);
			lDIFXMAPrivateConfiguration.ObjectClassDefinitionList.Add(objectClassDefinition);
			List<string> list2 = new List<string>();
			list2.Add("SPS-DistinguishedName");
			lDIFXMAConfiguration.AttributeInclusion = list2;
		}
		foreach (DSMLAttribute attribute in attributeList)
		{
			if (!dSML.AttributeDefinitions.Contains(attribute))
			{
				dSML.AttributeDefinitions.Add(attribute);
				dSMLObject.Attributes.Add(attribute.Name, value: false);
				objectClassDefinition.AttributeList.Add(attribute.Name, value: false);
				ObjectAttributeDefinition item = new ObjectAttributeDefinition(attribute.Name, !attribute.SingleValued, attribute.Syntax);
				lDIFXMAPrivateConfiguration.ObjectAttributeDefinitionList.Add(item);
			}
		}
		lDIFXMAConfiguration.LDIFXConfiguration = lDIFXMAPrivateConfiguration;
		((ResourceManager)lDIFXMAConfiguration)["SyncConfig-schema"].Value = DSML.Serialize(dSML);
		UniqueIdentifier val = (flag ? null : ((ResourceManager)originalMaConfiguration).ResourceIdentifier);
		if (flag)
		{
			val = ((ResourceManager)lDIFXMAConfiguration).CreateResource();
			originalMaConfiguration = new MAConfiguration(val.GetGuid());
		}
		else
		{
			((ResourceManager)lDIFXMAConfiguration).UpdateResource();
			originalMaConfiguration = new MAConfiguration(val.GetGuid());
		}
		if (flag)
		{
			UserProfileConfigManager.CreateBDCRunProfiles(originalMaConfiguration, mAPartition.ID);
		}
		else
		{
			UserProfileConfigManager.UpdateBDCRunProfiles(originalMaConfiguration, mAPartition.ID);
		}
		originalMaConfiguration = new MAConfiguration(val.GetGuid());
		List<string> list3 = new List<string>();
		list3 = originalMaConfiguration.AttributeInclusion;
		originalMaConfiguration.AttributeInclusion = list3;
		((ResourceManager)originalMaConfiguration).UpdateResource();
		if (flag)
		{
			originalMaConfiguration = new MAConfiguration(val.GetGuid());
			originalMaConfiguration.AddJoinProfile(EntityName, "person", "SPS-DistinguishedName", "distinguishedName");
			originalMaConfiguration.UpdateConfigParameters();
			((ResourceManager)originalMaConfiguration).UpdateResource();
		}
	}

	private LDIFXMAPrivateConfiguration CreateBDCMaPrivateConfiguration(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, string userName, Guid maPartitionID, LDIFXMAConfiguration maConfiguration, bool fIsNew)
	{
		string text = UserProfileConfigManager.CreateImportExportServiceUri(userProfileApplicationProxy);
		if (string.IsNullOrEmpty(text))
		{
			return null;
		}
		LDIFXMAPrivateConfiguration lDIFXMAPrivateConfiguration = null;
		if (fIsNew)
		{
			lDIFXMAPrivateConfiguration = new LDIFXMAPrivateConfiguration();
			lDIFXMAPrivateConfiguration.ExtensionFileName = "Microsoft.Office.Server.UserProfiles.ManagementAgent.dll";
			lDIFXMAPrivateConfiguration.ExportMode = LDIFXMAPrivateConfiguration.ExportModeType.CallBased;
			lDIFXMAPrivateConfiguration.ExportEnabled = true;
			lDIFXMAPrivateConfiguration.ImportEnabled = true;
			lDIFXMAPrivateConfiguration.ConnectionString = text;
			lDIFXMAPrivateConfiguration.ConnectionUser = userName;
			lDIFXMAPrivateConfiguration.DSMLCodePage = "65001";
		}
		else if (maConfiguration != null)
		{
			lDIFXMAPrivateConfiguration = maConfiguration.LDIFXConfiguration;
		}
		lDIFXMAPrivateConfiguration.ImportAnchorAttributes = null;
		Dictionary<string, IList<string>> dictionary = new Dictionary<string, IList<string>>();
		dictionary.Add(EntityName, null);
		lDIFXMAPrivateConfiguration.PerClassAnchorSettings = dictionary;
		List<LDIFPrimaryClassMapping> list = new List<LDIFPrimaryClassMapping>();
		LDIFPrimaryClassMapping lDIFPrimaryClassMapping = new LDIFPrimaryClassMapping();
		lDIFPrimaryClassMapping.PrimaryClass = EntityName;
		lDIFPrimaryClassMapping.ObjectClassValue = EntityName;
		list.Add(lDIFPrimaryClassMapping);
		lDIFXMAPrivateConfiguration.PrimaryClassMappings = list;
		if (lDIFXMAPrivateConfiguration == null)
		{
			return null;
		}
		Dictionary<string, string> dictionary2 = new Dictionary<string, string>();
		dictionary2.Add("PageSize", "1000");
		dictionary2.Add("MAName", "MOSSBDC-" + base.DisplayName);
		dictionary2.Add("InstanceName", SystemName);
		dictionary2.Add("EntityNameSpace", EntityNamespace);
		dictionary2.Add("FilterName", FilterName);
		dictionary2.Add("MossJoinAttribute", ProfilePropertyName);
		dictionary2.Add("BDCJoinAttribute", MappedAttribute);
		dictionary2.Add("PictureUrls", "PictureURL,SPS-LogoURL");
		lDIFXMAPrivateConfiguration.ParameterAttributes = dictionary2;
		lDIFXMAPrivateConfiguration.DefaultMAPartitionGUID = maPartitionID;
		return lDIFXMAPrivateConfiguration;
	}

	internal override void UpdateInternal()
	{
		if (base.Parent.UserProfileApplicationProxy.IsHosted || base.Parent.UserProfileApplicationProxy.NoILMUsed)
		{
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				string dbSchema;
				SqlSession profileDatabaseSqlSession = base.Parent.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.Parent.PartitionID, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, "profile_UpdateBusinessDataCatalogConnection");
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.Parent.PartitionID;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				sqlCommand.Parameters.Add("@displayName", SqlDbType.NVarChar, 128).Value = base.DisplayName;
				sqlCommand.Parameters.Add("@systemName", SqlDbType.NVarChar, 250).Value = SystemName;
				sqlCommand.Parameters.Add("@entityName", SqlDbType.NVarChar, 250).Value = EntityName;
				sqlCommand.Parameters.Add("@entityNamespace", SqlDbType.NVarChar, 250).Value = EntityNamespace;
				sqlCommand.Parameters.Add("@filterName", SqlDbType.NVarChar, 250).Value = FilterName;
				sqlCommand.Parameters.Add("@profilePropertyName", SqlDbType.NVarChar, 50).Value = ProfilePropertyName;
				sqlCommand.Parameters.Add("@mappedAttribute", SqlDbType.NVarChar, 50).Value = MappedAttribute;
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
				return;
			}
		}
		CreateUpdateBdcMa(base.Parent.UserProfileApplicationProxy);
	}

	public override void Delete()
	{
		if (base.Parent.UserProfileApplicationProxy.IsHosted || base.Parent.UserProfileApplicationProxy.NoILMUsed)
		{
			try
			{
				using SqlCommand sqlCommand = new SqlCommand();
				string dbSchema;
				SqlSession profileDatabaseSqlSession = base.Parent.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.Parent.PartitionID, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, "profile_DeleteBusinessDataCatalogConnection");
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.Parent.PartitionID;
				sqlCommand.Parameters.Add("@displayName", SqlDbType.NVarChar, 128).Value = base.DisplayName;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1835743079u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "BusinessDataCatalogConnection.Delete failed probably due to missing Sproc. Please ensure that psconfig has run successfully if recently patched. Exception: {0}", ex);
				throw;
			}
		}
		base.Delete();
	}
}
