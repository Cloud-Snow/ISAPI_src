using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents an exception in Windows SharePoint Services that occurs when running code on multiple front-end Web servers that modifies the same object, or when the servers use a mix of Windows SharePoint Services 3.0 and Windows SharePoint Services 2.0 object model code that modifies the same object.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPUpdatedConcurrencyException : SPConcurrencyException
{
	internal string TraceMessage;

	internal SPUpdatedConcurrencyException()
		: base(SPResource.GetString("UpdatedConcurrencyException"))
	{
	}

	internal SPUpdatedConcurrencyException(SPPersistedObject obj, LastUpdateInfo previousUpdate, LastUpdateInfo currentUpdate)
		: base(SPResource.GetString("UpdatedObjectConcurrencyException", obj.ToString(), previousUpdate.User, previousUpdate.Process, previousUpdate.Machine))
	{
		TraceMessage = SPResource.GetString("UpdatedObjectConcurrencyExceptionTraceMessage", obj.ToString(), previousUpdate.ToString(), currentUpdate.ToString(), "\n");
	}
}
