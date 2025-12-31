using System;

namespace Microsoft.Office.Server.UserProfiles.ManagementAgent;

internal class ProfileImportExportDirect : Microsoft.Office.Server.WebServiceDirectProxy, Microsoft.Office.Server.UserProfiles.ManagementAgent.IProfileImportExportService
{
	public ProfileImportExportDirect(Uri uri)
		: base("Microsoft.Office.Server.UserProfiles.ProfileImportExportService", "Microsoft.Sharepoint.Portal", uri)
	{
	}

	public long InitializeProfileImportExportProcess()
	{
		return (long)Invoke("InitializeProfileImportExportProcess");
	}

	public void FinalizeProfileImportExportProcess(long importExportId)
	{
		Invoke("FinalizeProfileImportExportProcess", importExportId);
	}

	public string GetProfileImportClientMode()
	{
		return (string)Invoke("GetProfileImportClientMode");
	}

	public Guid[] GetPartitionIds()
	{
		return (Guid[])Invoke("GetPartitionIds");
	}

	public ImportExportProperties[] GetImportProperties()
	{
		return (ImportExportProperties[])Invoke("GetImportProperties");
	}

	public ProfileChangeDataContainer RetrieveProfileChangeDataFull(long importExportId, string objectClass, string[] propertyList, long recordId, int pageSize, Guid partitionId)
	{
		return (ProfileChangeDataContainer)Invoke("RetrieveProfileChangeDataFull", importExportId, objectClass, propertyList, recordId, pageSize, partitionId);
	}

	public ProfileChangeDataContainer RetrieveProfileChangeDataDelta(long importExportId, string objectClass, string[] propertyList, string changeToken, int pageSize, Guid partitionId)
	{
		return (ProfileChangeDataContainer)Invoke("RetrieveProfileChangeDataDelta", importExportId, objectClass, propertyList, changeToken, pageSize, partitionId);
	}

	public ProfileChangeDataContainer RetrieveBDCProfileChangeData(string instanceName, string entityNameSpace, string entityName, string filterName, string mossJoinAttribute, string bdcJoinAttribute, string[] propertyList, long recordId, int pageSize, Guid partitionId)
	{
		return (ProfileChangeDataContainer)Invoke("RetrieveBDCProfileChangeData", instanceName, entityNameSpace, entityName, filterName, mossJoinAttribute, bdcJoinAttribute, propertyList, recordId, pageSize, partitionId);
	}

	public bool UpdateWithProfileChangeData(long importExportId, ProfileChangeData[] profileChangeData)
	{
		return (bool)Invoke("UpdateWithProfileChangeData", importExportId, profileChangeData);
	}
}
