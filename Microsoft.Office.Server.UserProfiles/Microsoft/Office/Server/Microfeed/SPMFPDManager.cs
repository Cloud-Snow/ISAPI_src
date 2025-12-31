using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedPostDefinitionManager", ServerTypeId = "920620DC-6444-4A81-8961-34327A33966A")]
[Obsolete("This class is for Internal use only", false)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMFPDManager
{
	private SPServiceContext m_ServiceContext;

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UPAProxy;

	private Guid m_PartitionID = Guid.Empty;

	private Dictionary<string, long> m_KnownDefinitionIDs = new Dictionary<string, long>();

	private Dictionary<long, SPMFPDefinition> m_KnownDefinitions = new Dictionary<long, SPMFPDefinition>();

	internal bool IsAdmin => m_UPAProxy.CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles);

	[ClientCallable]
	public SPMFPDManager()
		: this(Microsoft.Office.Server.Microfeed.SPMicrofeedContext.Current.ServiceContext)
	{
	}

	public SPMFPDManager(SPServiceContext serviceContext)
	{
		try
		{
			if (null == serviceContext)
			{
				throw new ArgumentNullException("serviceContext");
			}
			m_ServiceContext = serviceContext;
			m_UPAProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(m_ServiceContext);
			m_PartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2393427u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMFPDManger.SPMFDManager:Exception: {0}", ex);
			throw;
		}
	}

	[ClientCallable]
	public SPMFPDefinition GetMicrofeedPostDefinition(string definitionName)
	{
		try
		{
			if (string.IsNullOrWhiteSpace(definitionName))
			{
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "definitionName");
			}
			SPMFPDefinition value = null;
			if (!m_KnownDefinitionIDs.TryGetValue(definitionName, out var value2) || !m_KnownDefinitions.TryGetValue(value2, out value))
			{
				value = Microsoft.Office.Server.Microfeed.SPMFPDCache.Cache.GetMicrofeedPostDefinition(m_PartitionID, definitionName);
				if (value == null)
				{
					value = new SPMFPDefinition(m_ServiceContext, definitionName);
					Microsoft.Office.Server.Microfeed.SPMFPDCache.Cache.PutMicrofeedPostDefinition(value);
				}
				m_KnownDefinitionIDs[definitionName] = value.DefinitionId;
				m_KnownDefinitions[value.DefinitionId] = value;
			}
			return value;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2393428u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMFPDManger.GetMicrofeedPostDefinition(definitionName):Exception: {0}", ex);
			throw;
		}
	}

	[ClientCallable]
	public SPMFPDefinition GetMicrofeedPostDefinition(long definitionId)
	{
		try
		{
			SPMFPDefinition value = null;
			if (!m_KnownDefinitions.TryGetValue(definitionId, out value))
			{
				value = Microsoft.Office.Server.Microfeed.SPMFPDCache.Cache.GetMicrofeedPostDefinition(m_PartitionID, definitionId);
				if (value == null)
				{
					value = new SPMFPDefinition(m_ServiceContext, definitionId);
					Microsoft.Office.Server.Microfeed.SPMFPDCache.Cache.PutMicrofeedPostDefinition(value);
				}
				m_KnownDefinitionIDs[value.DefinitionName] = value.DefinitionId;
				m_KnownDefinitions[value.DefinitionId] = value;
			}
			return value;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2393429u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMFPDManger.GetMicrofeedPostDefinition(definitionId):Exception: {0}", ex);
			throw;
		}
	}

	[ClientCallable]
	public List<SPMFPDefinition> GetMicrofeedPostDefinitions()
	{
		try
		{
			List<SPMFPDefinition> list = new List<SPMFPDefinition>();
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				string dbSchema;
				SqlSession profileDatabaseSqlSession = m_UPAProxy.GetProfileDatabaseSqlSession(m_PartitionID, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, "MFPD_FetchAllDefinitions");
				sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = m_PartitionID;
				sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (sqlDataReader.HasRows)
				{
					while (sqlDataReader.Read())
					{
						list.Add(new SPMFPDefinition(m_ServiceContext, sqlDataReader));
					}
				}
			}
			foreach (SPMFPDefinition item in list)
			{
				m_KnownDefinitionIDs[item.DefinitionName] = item.DefinitionId;
				m_KnownDefinitions[item.DefinitionId] = item;
				SPMFPDefinition microfeedPostDefinition = Microsoft.Office.Server.Microfeed.SPMFPDCache.Cache.GetMicrofeedPostDefinition(m_PartitionID, item.DefinitionName);
				if (microfeedPostDefinition == null)
				{
					Microsoft.Office.Server.Microfeed.SPMFPDCache.Cache.PutMicrofeedPostDefinition(item);
				}
			}
			return list;
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1050144u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "Microfeed post definition: database exception: {0}: {1}", "MFPD_FetchAllDefinitions", ex.ToString());
			throw new MicrofeedException(SPMicrofeedStatusCode.SP_MFPD_DataBase_Exception, ex);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2393430u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMFPDManger.GetMicrofeedPostDefinitions:Exception: {0}", ex2);
			throw;
		}
	}

	[ClientCallable]
	public SPMFPDefinition NewMicrofeedPostDefinition(string definitionName)
	{
		try
		{
			if (string.IsNullOrWhiteSpace(definitionName))
			{
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "definitionName");
			}
			ThrowIfNotAdmin();
			SPMFPDefinition sPMFPDefinition = new SPMFPDefinition(m_ServiceContext);
			sPMFPDefinition.DefinitionName = definitionName;
			return sPMFPDefinition;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2393431u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMFPDManger.NewMicrofeedPostDefinition:Exception: {0}", ex);
			throw;
		}
	}

	[ClientCallable]
	public SPMFPDefinition UpdateMicrofeedPostDefinition(SPMFPDefinition postDefinition)
	{
		try
		{
			if (postDefinition == null)
			{
				throw new ArgumentNullException("postDefinition");
			}
			if (postDefinition.IsDefault)
			{
				throw new MicrofeedException(SPMicrofeedStatusCode.SP_MFPD_Invalid_Operation, StringResourceManager.GetString("Microfeed_PostDefinition_Invalid_OOB_Operation"));
			}
			ThrowIfNotAdmin();
			if (IsValidUser(postDefinition.PartitionId))
			{
				if (postDefinition.DefinitionId != 0)
				{
					postDefinition.UpdateDefinition();
				}
				else
				{
					postDefinition.CreateDefinition();
				}
				Microsoft.Office.Server.Microfeed.SPMFPDCache.Cache.UpdateMicrofeedPostDefinition(postDefinition);
				m_KnownDefinitionIDs[postDefinition.DefinitionName] = postDefinition.DefinitionId;
				m_KnownDefinitions[postDefinition.DefinitionId] = postDefinition;
			}
			return postDefinition;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2393432u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMFPDManger.UpdateMicrofeedPostDefinition:Exception: {0}", ex);
			throw;
		}
	}

	[ClientCallable]
	public bool DeleteMicrofeedPostDefinition(SPMFPDefinition postDefinition)
	{
		try
		{
			if (postDefinition == null)
			{
				throw new ArgumentNullException("postDefinition");
			}
			if (postDefinition.IsDefault)
			{
				throw new MicrofeedException(SPMicrofeedStatusCode.SP_MFPD_Invalid_Operation, StringResourceManager.GetString("Microfeed_PostDefinition_Invalid_OOB_Operation"));
			}
			if (IsValidUser(postDefinition.PartitionId))
			{
				Microsoft.Office.Server.Microfeed.SPMFPDCache.Cache.DeleteMicrofeedPostDefinition(postDefinition);
				if (m_KnownDefinitionIDs.ContainsKey(postDefinition.DefinitionName))
				{
					m_KnownDefinitionIDs.Remove(postDefinition.DefinitionName);
				}
				if (m_KnownDefinitions.ContainsKey(postDefinition.DefinitionId))
				{
					m_KnownDefinitions.Remove(postDefinition.DefinitionId);
				}
				postDefinition.DeleteDefinition();
			}
			return true;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2393433u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMFPDManger.DeleteMicrofeedPostDefinition:Exception: {0}", ex);
			throw;
		}
	}

	private bool IsValidUser(Guid postDefinitionPartitionId)
	{
		ThrowIfNotAdmin();
		if (postDefinitionPartitionId != m_PartitionID)
		{
			ULS.SendTraceTag(1127563u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "Microfeed.SPMFPDManager.IsValidUser: Invalid partition ID. Expected : [{0}], Actual:[{1}]", postDefinitionPartitionId, m_PartitionID);
			throw new MicrofeedException(SPMicrofeedStatusCode.SP_MFPD_Partition_Mismatch, StringResourceManager.GetString("Microfeed_PostDefinition_PartitionMismatch"));
		}
		return true;
	}

	internal void ThrowIfNotAdmin()
	{
		if (!IsAdmin)
		{
			ULS.SendTraceTag(1127564u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "Microfeed.SPMFPDManager.ThrowIfNotAdmin: User does not have appropriate permissions to do this operation.]");
			throw new MicrofeedException(SPMicrofeedStatusCode.InsufficientPermissions, StringResourceManager.GetString("Microfeed_PostDefinition_AccessDenied"));
		}
	}

	internal string GetDefinitionName(long definitionId)
	{
		SPMFPDefinition value = null;
		if (!m_KnownDefinitions.TryGetValue(definitionId, out value))
		{
			value = GetMicrofeedPostDefinition(definitionId);
		}
		if (value == null)
		{
			return string.Empty;
		}
		return value.DefinitionName;
	}
}
