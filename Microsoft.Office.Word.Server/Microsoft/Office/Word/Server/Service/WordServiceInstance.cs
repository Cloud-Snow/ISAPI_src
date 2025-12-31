using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.ConversionServices;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Word.Server.Service;

/// <summary>Represents a single instance of the service on a specific back-end application server.</summary>
[Guid("B0375BD3-7015-4C7A-A825-D664CAD7E804")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class WordServiceInstance : SPIisWebServiceInstance, IFormattable
{
	/// <summary>Gets a value specifying the object's type name.</summary>
	/// <value>A string specifying the type name for the object, used in Central Administration to show the object's type.</value>
	public override string TypeName => ResourceHelper.GetString(LocStringId.WordServiceInstanceTypeName);

	/// <summary>For internal use only.</summary>
	public WordServiceInstance()
	{
	}

	internal WordServiceInstance(string name, SPServer server, WordService service)
		: base(server, service)
	{
		Log.TraceTag(1832024422u, Log.Category.ServiceInit, Log.Level.Info, "Creating new service instance for {0:T} on server {1}", service, server);
	}

	internal static WordServiceInstance FindServiceInstance(SPServer server, bool throwIfNotFound)
	{
		WordServiceInstance value = server.ServiceInstances.GetValue<WordServiceInstance>();
		if (value == null && throwIfNotFound)
		{
			throw new InvalidOperationException(ResourceHelper.FormatString(LocStringId.ServiceInstanceNotFound_Server, server));
		}
		return value;
	}

	public string ToString(string format, IFormatProvider formatProvider)
	{
		return this.ToFixedTraceString(format, TypeName, formatProvider);
	}

	/// <summary>Remove the service instance from the machine.</summary>
	public override void Delete()
	{
		Log.TraceTag(1832024423u, Log.Category.ServiceInit, Log.Level.Info, "{0:T}: Deleting from server {1}", this, base.Server);
		base.Delete();
	}

	/// <summary>Start the service instance on the machine.</summary>
	public override void Provision()
	{
		Log.TraceTag(1832024424u, Log.Category.ServiceInit, Log.Level.Info, "{0:T}: Starting on server {1}", this, base.Server);
		base.Provision();
	}

	/// <summary>Stop the service instance on the machine.</summary>
	public override void Unprovision()
	{
		Log.TraceTag(1832024425u, Log.Category.ServiceInit, Log.Level.Info, "{0:T}: Stopping on server {1}", this, base.Server);
		base.Unprovision();
	}

	public override bool ShouldProvision(SPServerRole serverRole)
	{
		if (SPServerRole.SingleServerFarm != serverRole)
		{
			return SPServerRole.Application == serverRole;
		}
		return true;
	}
}
