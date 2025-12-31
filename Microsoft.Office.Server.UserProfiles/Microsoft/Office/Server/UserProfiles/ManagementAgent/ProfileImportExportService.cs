using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;
using System.Threading;
using System.Web.Services;
using System.Web.Services.Description;
using System.Web.Services.Protocols;
using System.Xml.Serialization;

namespace Microsoft.Office.Server.UserProfiles.ManagementAgent;

[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("System.Web.Services", "2.0.50727.3053")]
[WebServiceBinding(Name = "ProfileImportExportServiceSoap", Namespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService")]
[XmlInclude(typeof(ProfileChangeData[]))]
[XmlInclude(typeof(PropertyChangeData[]))]
[XmlInclude(typeof(object[]))]
public class ProfileImportExportService : SoapHttpClientProtocol
{
	private SendOrPostCallback InitializeProfileImportExportProcessOperationCompleted;

	private SendOrPostCallback FinalizeProfileImportExportProcessOperationCompleted;

	private SendOrPostCallback GetProfileImportClientModeOperationCompleted;

	private SendOrPostCallback GetPartitionIdsOperationCompleted;

	private SendOrPostCallback GetImportPropertiesOperationCompleted;

	private SendOrPostCallback RetrieveProfileChangeDataFullOperationCompleted;

	private SendOrPostCallback RetrieveProfileChangeDataDeltaOperationCompleted;

	private SendOrPostCallback RetrieveBDCProfileChangeDataOperationCompleted;

	private SendOrPostCallback UpdateWithProfileChangeDataOperationCompleted;

	private bool useDefaultCredentialsSetExplicitly;

	public new string Url
	{
		get
		{
			return base.Url;
		}
		set
		{
			if (IsLocalFileSystemWebService(base.Url) && !useDefaultCredentialsSetExplicitly && !IsLocalFileSystemWebService(value))
			{
				base.UseDefaultCredentials = false;
			}
			base.Url = value;
		}
	}

	public new bool UseDefaultCredentials
	{
		get
		{
			return base.UseDefaultCredentials;
		}
		set
		{
			base.UseDefaultCredentials = value;
			useDefaultCredentialsSetExplicitly = true;
		}
	}

	public event InitializeProfileImportExportProcessCompletedEventHandler InitializeProfileImportExportProcessCompleted;

	public event FinalizeProfileImportExportProcessCompletedEventHandler FinalizeProfileImportExportProcessCompleted;

	public event GetProfileImportClientModeCompletedEventHandler GetProfileImportClientModeCompleted;

	public event GetPartitionIdsCompletedEventHandler GetPartitionIdsCompleted;

	public event GetImportPropertiesCompletedEventHandler GetImportPropertiesCompleted;

	public event RetrieveProfileChangeDataFullCompletedEventHandler RetrieveProfileChangeDataFullCompleted;

	public event RetrieveProfileChangeDataDeltaCompletedEventHandler RetrieveProfileChangeDataDeltaCompleted;

	public event RetrieveBDCProfileChangeDataCompletedEventHandler RetrieveBDCProfileChangeDataCompleted;

	public event UpdateWithProfileChangeDataCompletedEventHandler UpdateWithProfileChangeDataCompleted;

	public ProfileImportExportService()
	{
		useDefaultCredentialsSetExplicitly = true;
	}

	[SoapDocumentMethod("http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService/InitializeProfileImportExportProcess", RequestNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", ResponseNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Wrapped)]
	public long InitializeProfileImportExportProcess()
	{
		object[] array = Invoke("InitializeProfileImportExportProcess", new object[0]);
		return (long)array[0];
	}

	public void InitializeProfileImportExportProcessAsync()
	{
		InitializeProfileImportExportProcessAsync(null);
	}

	public void InitializeProfileImportExportProcessAsync(object userState)
	{
		if (InitializeProfileImportExportProcessOperationCompleted == null)
		{
			InitializeProfileImportExportProcessOperationCompleted = OnInitializeProfileImportExportProcessOperationCompleted;
		}
		InvokeAsync("InitializeProfileImportExportProcess", new object[0], InitializeProfileImportExportProcessOperationCompleted, userState);
	}

	private void OnInitializeProfileImportExportProcessOperationCompleted(object arg)
	{
		if (this.InitializeProfileImportExportProcessCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.InitializeProfileImportExportProcessCompleted(this, new InitializeProfileImportExportProcessCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	[SoapDocumentMethod("http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService/FinalizeProfileImportExportProcess", RequestNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", ResponseNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Wrapped)]
	public void FinalizeProfileImportExportProcess(long importExportId)
	{
		Invoke("FinalizeProfileImportExportProcess", new object[1] { importExportId });
	}

	public void FinalizeProfileImportExportProcessAsync(long importExportId)
	{
		FinalizeProfileImportExportProcessAsync(importExportId, null);
	}

	public void FinalizeProfileImportExportProcessAsync(long importExportId, object userState)
	{
		if (FinalizeProfileImportExportProcessOperationCompleted == null)
		{
			FinalizeProfileImportExportProcessOperationCompleted = OnFinalizeProfileImportExportProcessOperationCompleted;
		}
		InvokeAsync("FinalizeProfileImportExportProcess", new object[1] { importExportId }, FinalizeProfileImportExportProcessOperationCompleted, userState);
	}

	private void OnFinalizeProfileImportExportProcessOperationCompleted(object arg)
	{
		if (this.FinalizeProfileImportExportProcessCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.FinalizeProfileImportExportProcessCompleted(this, new AsyncCompletedEventArgs(e.Error, e.Cancelled, e.UserState));
		}
	}

	[SoapDocumentMethod("http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService/GetProfileImportClientMode", RequestNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", ResponseNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Wrapped)]
	public string GetProfileImportClientMode()
	{
		object[] array = Invoke("GetProfileImportClientMode", new object[0]);
		return (string)array[0];
	}

	public void GetProfileImportClientModeAsync()
	{
		GetProfileImportClientModeAsync(null);
	}

	public void GetProfileImportClientModeAsync(object userState)
	{
		if (GetProfileImportClientModeOperationCompleted == null)
		{
			GetProfileImportClientModeOperationCompleted = OnGetProfileImportClientModeOperationCompleted;
		}
		InvokeAsync("GetProfileImportClientMode", new object[0], GetProfileImportClientModeOperationCompleted, userState);
	}

	private void OnGetProfileImportClientModeOperationCompleted(object arg)
	{
		if (this.GetProfileImportClientModeCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.GetProfileImportClientModeCompleted(this, new AsyncCompletedEventArgs(e.Error, e.Cancelled, e.UserState));
		}
	}

	[SoapDocumentMethod("http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService/GetPartitionIds", RequestNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", ResponseNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Wrapped)]
	public Guid[] GetPartitionIds()
	{
		object[] array = Invoke("GetPartitionIds", new object[0]);
		return (Guid[])array[0];
	}

	public void GetPartitionIdsAsync()
	{
		GetPartitionIdsAsync(null);
	}

	public void GetPartitionIdsAsync(object userState)
	{
		if (GetPartitionIdsOperationCompleted == null)
		{
			GetPartitionIdsOperationCompleted = OnGetPartitionIdsOperationCompleted;
		}
		InvokeAsync("GetPartitionIds", new object[0], GetPartitionIdsOperationCompleted, userState);
	}

	private void OnGetPartitionIdsOperationCompleted(object arg)
	{
		if (this.GetPartitionIdsCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.GetPartitionIdsCompleted(this, new GetPartitionIdsCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	[SoapDocumentMethod("http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService/GetImportProperties", RequestNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", ResponseNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Wrapped)]
	public ImportExportProperties[] GetImportProperties()
	{
		object[] array = Invoke("GetImportProperties", new object[0]);
		return (ImportExportProperties[])array[0];
	}

	public void GetImportPropertiesAsync()
	{
		GetImportPropertiesAsync(null);
	}

	public void GetImportPropertiesAsync(object userState)
	{
		if (GetImportPropertiesOperationCompleted == null)
		{
			GetImportPropertiesOperationCompleted = OnGetImportPropertiesOperationCompleted;
		}
		InvokeAsync("GetImportProperties", new object[0], GetImportPropertiesOperationCompleted, userState);
	}

	private void OnGetImportPropertiesOperationCompleted(object arg)
	{
		if (this.GetImportPropertiesCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.GetImportPropertiesCompleted(this, new GetImportPropertiesCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	[SoapDocumentMethod("http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService/RetrieveProfileChangeDataFull", RequestNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", ResponseNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Wrapped)]
	public ProfileChangeDataContainer RetrieveProfileChangeDataFull(long importExportId, string objectClass, string[] propertyList, long recordId, int pageSize, Guid partitionId)
	{
		object[] array = Invoke("RetrieveProfileChangeDataFull", new object[6] { importExportId, objectClass, propertyList, recordId, pageSize, partitionId });
		return (ProfileChangeDataContainer)array[0];
	}

	public void RetrieveProfileChangeDataFullAsync(long importExportId, string objectClass, string[] propertyList, long recordId, int pageSize, Guid partitionId)
	{
		RetrieveProfileChangeDataFullAsync(importExportId, objectClass, propertyList, recordId, pageSize, partitionId, null);
	}

	public void RetrieveProfileChangeDataFullAsync(long importExportId, string objectClass, string[] propertyList, long recordId, int pageSize, Guid partitionId, object userState)
	{
		if (RetrieveProfileChangeDataFullOperationCompleted == null)
		{
			RetrieveProfileChangeDataFullOperationCompleted = OnRetrieveProfileChangeDataFullOperationCompleted;
		}
		InvokeAsync("RetrieveProfileChangeDataFull", new object[6] { importExportId, objectClass, propertyList, recordId, pageSize, partitionId }, RetrieveProfileChangeDataFullOperationCompleted, userState);
	}

	private void OnRetrieveProfileChangeDataFullOperationCompleted(object arg)
	{
		if (this.RetrieveProfileChangeDataFullCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.RetrieveProfileChangeDataFullCompleted(this, new RetrieveProfileChangeDataFullCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	[SoapDocumentMethod("http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService/RetrieveProfileChangeDataDelta", RequestNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", ResponseNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Wrapped)]
	public ProfileChangeDataContainer RetrieveProfileChangeDataDelta(long importExportId, string objectClass, string[] propertyList, string changeToken, int pageSize, Guid partitionId)
	{
		object[] array = Invoke("RetrieveProfileChangeDataDelta", new object[6] { importExportId, objectClass, propertyList, changeToken, pageSize, partitionId });
		return (ProfileChangeDataContainer)array[0];
	}

	public void RetrieveProfileChangeDataDeltaAsync(long importExportId, string objectClass, string[] propertyList, string changeToken, int pageSize, Guid partitionId)
	{
		RetrieveProfileChangeDataDeltaAsync(importExportId, objectClass, propertyList, changeToken, pageSize, partitionId, null);
	}

	public void RetrieveProfileChangeDataDeltaAsync(long importExportId, string objectClass, string[] propertyList, string changeToken, int pageSize, Guid partitionId, object userState)
	{
		if (RetrieveProfileChangeDataDeltaOperationCompleted == null)
		{
			RetrieveProfileChangeDataDeltaOperationCompleted = OnRetrieveProfileChangeDataDeltaOperationCompleted;
		}
		InvokeAsync("RetrieveProfileChangeDataDelta", new object[6] { importExportId, objectClass, propertyList, changeToken, pageSize, partitionId }, RetrieveProfileChangeDataDeltaOperationCompleted, userState);
	}

	private void OnRetrieveProfileChangeDataDeltaOperationCompleted(object arg)
	{
		if (this.RetrieveProfileChangeDataDeltaCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.RetrieveProfileChangeDataDeltaCompleted(this, new RetrieveProfileChangeDataDeltaCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	[SoapDocumentMethod("http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService/RetrieveBDCProfileChangeData", RequestNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", ResponseNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Wrapped)]
	public ProfileChangeDataContainer RetrieveBDCProfileChangeData(string instanceName, string entityNameSpace, string entityName, string filterName, string mossJoinAttribute, string bdcJoinAttribute, string[] propertyList, long recordId, int pageSize, Guid partitionId)
	{
		object[] array = Invoke("RetrieveBDCProfileChangeData", new object[10] { instanceName, entityNameSpace, entityName, filterName, mossJoinAttribute, bdcJoinAttribute, propertyList, recordId, pageSize, partitionId });
		return (ProfileChangeDataContainer)array[0];
	}

	public void RetrieveBDCProfileChangeDataAsync(string instanceName, string entityNameSpace, string entityName, string filterName, string mossJoinAttribute, string bdcJoinAttribute, string[] propertyList, long recordId, int pageSize, Guid partitionId)
	{
		RetrieveBDCProfileChangeDataAsync(instanceName, entityNameSpace, entityName, filterName, mossJoinAttribute, bdcJoinAttribute, propertyList, recordId, pageSize, partitionId, null);
	}

	public void RetrieveBDCProfileChangeDataAsync(string instanceName, string entityNameSpace, string entityName, string filterName, string mossJoinAttribute, string bdcJoinAttribute, string[] propertyList, long recordId, int pageSize, Guid partitionId, object userState)
	{
		if (RetrieveBDCProfileChangeDataOperationCompleted == null)
		{
			RetrieveBDCProfileChangeDataOperationCompleted = OnRetrieveBDCProfileChangeDataOperationCompleted;
		}
		InvokeAsync("RetrieveBDCProfileChangeData", new object[10] { instanceName, entityNameSpace, entityName, filterName, mossJoinAttribute, bdcJoinAttribute, propertyList, recordId, pageSize, partitionId }, RetrieveBDCProfileChangeDataOperationCompleted, userState);
	}

	private void OnRetrieveBDCProfileChangeDataOperationCompleted(object arg)
	{
		if (this.RetrieveBDCProfileChangeDataCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.RetrieveBDCProfileChangeDataCompleted(this, new RetrieveBDCProfileChangeDataCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	[SoapDocumentMethod("http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService/UpdateWithProfileChangeData", RequestNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", ResponseNamespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Wrapped)]
	public bool UpdateWithProfileChangeData(long importExportId, ProfileChangeData[] profileChangeData)
	{
		object[] array = Invoke("UpdateWithProfileChangeData", new object[2] { importExportId, profileChangeData });
		return (bool)array[0];
	}

	public void UpdateWithProfileChangeDataAsync(long importExportId, ProfileChangeData[] profileChangeData)
	{
		UpdateWithProfileChangeDataAsync(importExportId, profileChangeData, null);
	}

	public void UpdateWithProfileChangeDataAsync(long importExportId, ProfileChangeData[] profileChangeData, object userState)
	{
		if (UpdateWithProfileChangeDataOperationCompleted == null)
		{
			UpdateWithProfileChangeDataOperationCompleted = OnUpdateWithProfileChangeDataOperationCompleted;
		}
		InvokeAsync("UpdateWithProfileChangeData", new object[2] { importExportId, profileChangeData }, UpdateWithProfileChangeDataOperationCompleted, userState);
	}

	private void OnUpdateWithProfileChangeDataOperationCompleted(object arg)
	{
		if (this.UpdateWithProfileChangeDataCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.UpdateWithProfileChangeDataCompleted(this, new UpdateWithProfileChangeDataCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	public new void CancelAsync(object userState)
	{
		base.CancelAsync(userState);
	}

	private bool IsLocalFileSystemWebService(string url)
	{
		if (url == null || url == string.Empty)
		{
			return false;
		}
		Uri uri = new Uri(url);
		if (uri.Port >= 1024 && string.Compare(uri.Host, "localHost", StringComparison.OrdinalIgnoreCase) == 0)
		{
			return true;
		}
		return false;
	}
}
