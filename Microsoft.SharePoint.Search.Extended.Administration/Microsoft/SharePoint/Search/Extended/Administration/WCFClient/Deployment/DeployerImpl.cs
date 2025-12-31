using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Deployment;
using Microsoft.SharePoint.Search.Extended.Administration.Linguistics;
using Microsoft.SharePoint.Search.Extended.Administration.Service;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient.Deployment;

internal class DeployerImpl : ServiceClient<ServiceLocator<DeploymentService>, DeploymentService>, Deployer
{
	public DeployerImpl(ServiceLocator<DeploymentService> serviceLocator)
		: base(serviceLocator)
	{
	}

	public void Deploy(LinguisticType type)
	{
		if (!type.Equals(LinguisticType.ENTITYEXTRACTION) && !type.Equals(LinguisticType.SPELLCHECKING))
		{
			throw new ArgumentException("Unsupported LinguisticType: " + Enum.GetName(typeof(LinguisticType), type));
		}
		interceptor.ExecuteVoid(delegate
		{
			base.Service.Deploy(type);
		});
	}
}
