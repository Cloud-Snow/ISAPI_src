using System;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.SharepointIsolation;

public sealed class ServiceApplicationInstanceProvisioningJobDefinition : SPAdministrationServiceJobDefinition
{
	[Persisted]
	private Guid applicationId;

	[Persisted]
	private Guid serviceInstanceId;

	public override string Description => SPResource.GetString(CultureInfo.CurrentCulture, "ServiceApplicationInstanceProvisioningJobDescription");

	public override string DisplayName => SPResource.GetString(CultureInfo.CurrentCulture, "ServiceApplicationInstanceProvisioningJobTitle");

	public ServiceApplicationInstanceProvisioningJobDefinition()
	{
	}

	internal ServiceApplicationInstanceProvisioningJobDefinition(Microsoft.Office.Server.Search.SharepointIsolation.IServiceInstanceProvisioningApplication application, SPServer server, Guid serviceInstanceId)
		: base(GetJobName(application, server, serviceInstanceId), application.Service, server, SPJobLockType.None)
	{
		applicationId = application.Id;
		this.serviceInstanceId = serviceInstanceId;
	}

	private static string GetJobName(Microsoft.Office.Server.Search.SharepointIsolation.IServiceInstanceProvisioningApplication application, SPServer server, Guid serviceInstanceId)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0}.{1}.{2}", new object[3] { server.DisplayName, application.Name, serviceInstanceId });
	}

	public override void Execute(Guid targetInstanceId)
	{
		SPServiceInstance sPServiceInstance = base.Farm.GetObject(serviceInstanceId) as SPServiceInstance;
		if (!(base.Farm.GetObject(applicationId) is Microsoft.Office.Server.Search.SharepointIsolation.IServiceInstanceProvisioningApplication serviceInstanceProvisioningApplication))
		{
			ULS.SendTraceTag(9303894u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "There is no ServiceApplication with Id: {0} in the Farm Id: {1}", applicationId, base.Farm.Id);
			return;
		}
		if (sPServiceInstance == null)
		{
			ULS.SendTraceTag(9303895u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "There is no ServiceInstance with Id: {0} in the Farm Id: {1}", serviceInstanceId, base.Farm.Id);
			return;
		}
		if (sPServiceInstance.Status != SPObjectStatus.Online)
		{
			string strMessage = string.Format(CultureInfo.InvariantCulture, "JobId ({0}) is executed for ServiceInstanceId ({1}) with Status {2}. Job execution terminated.", new object[3] { base.Id, sPServiceInstance.Id, sPServiceInstance.Status });
			throw new SPException(strMessage);
		}
		serviceInstanceProvisioningApplication.ProvisionLocal(sPServiceInstance);
	}
}
