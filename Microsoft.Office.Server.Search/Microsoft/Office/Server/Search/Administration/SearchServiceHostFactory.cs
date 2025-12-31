using System;
using System.Security.Permissions;
using System.ServiceModel;
using System.ServiceModel.Activation;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class SearchServiceHostFactory : ServiceHostFactoryBase
{
	public override ServiceHostBase CreateServiceHost(string constructorString, Uri[] baseAddresses)
	{
		ServiceHost serviceHost = new ServiceHost(typeof(SearchServiceApplication), baseAddresses);
		SPIisWebServiceApplication.ConfigureServiceHost(serviceHost, SPServiceAuthenticationMode.Claims);
		return serviceHost;
	}
}
