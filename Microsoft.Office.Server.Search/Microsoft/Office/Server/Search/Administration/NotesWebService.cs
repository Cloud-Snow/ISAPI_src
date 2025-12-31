using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.ServiceModel;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("e2fb2963-9264-41d9-a97e-c923d8e431a5")]
[ServiceBehavior(IncludeExceptionDetailInFaults = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class NotesWebService : SPIisWebService, IServiceAdministration
{
	public override string TypeName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesConnectorWebServiceTypeName);

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesConnectorWebServiceDescription);

	public NotesWebService()
	{
	}

	internal NotesWebService(string name, SPFarm farm)
		: base(farm)
	{
	}

	public Type[] GetApplicationTypes()
	{
		return new Type[1] { typeof(Microsoft.Office.Server.Search.Administration.NotesWebServiceApplication) };
	}

	public SPPersistedTypeDescription GetApplicationTypeDescription(Type serviceApplicationType)
	{
		if (serviceApplicationType != typeof(Microsoft.Office.Server.Search.Administration.NotesWebServiceApplication))
		{
			throw new NotSupportedException();
		}
		return new SPPersistedTypeDescription(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesConnectorWebServiceName), Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesConnectorWebServiceDescription));
	}

	public SPServiceApplication CreateApplication(string name, Type serviceApplicationType, SPServiceProvisioningContext provisioningContext)
	{
		if (serviceApplicationType != typeof(Microsoft.Office.Server.Search.Administration.NotesWebServiceApplication))
		{
			throw new NotSupportedException();
		}
		Microsoft.Office.Server.Search.Administration.NotesWebServiceApplication notesWebServiceApplication = base.Farm.GetObject(name, base.Id, serviceApplicationType) as Microsoft.Office.Server.Search.Administration.NotesWebServiceApplication;
		if (null == notesWebServiceApplication)
		{
			notesWebServiceApplication = Microsoft.Office.Server.Search.Administration.NotesWebServiceApplication.Create(name, this, provisioningContext.IisWebServiceApplicationPool);
		}
		return notesWebServiceApplication;
	}

	public SPServiceApplicationProxy CreateProxy(string name, SPServiceApplication serviceApplication, SPServiceProvisioningContext provisioningContext)
	{
		if (null == serviceApplication)
		{
			throw new ArgumentNullException("serviceApplication");
		}
		if (serviceApplication.GetType() != typeof(Microsoft.Office.Server.Search.Administration.NotesWebServiceApplication))
		{
			throw new NotSupportedException();
		}
		NotesWebServiceProxy notesWebServiceProxy = (NotesWebServiceProxy)base.Farm.GetObject(string.Empty, base.Farm.Id, typeof(NotesWebServiceProxy));
		if (null == notesWebServiceProxy)
		{
			throw new InvalidOperationException("NotesWebServiceProxy doesn't exist in the farm");
		}
		NotesWebApplicationProxy notesWebApplicationProxy = notesWebServiceProxy.ApplicationProxies.GetValue<NotesWebApplicationProxy>(name);
		if (null == notesWebApplicationProxy)
		{
			notesWebApplicationProxy = new NotesWebApplicationProxy(name, notesWebServiceProxy, ((Microsoft.Office.Server.Search.Administration.NotesWebServiceApplication)serviceApplication).Uri);
		}
		return notesWebApplicationProxy;
	}

	public override SPCreateApplicationOptions GetCreateApplicationOptions(Type serviceApplicationType)
	{
		return SPCreateApplicationOptions.Optional;
	}
}
