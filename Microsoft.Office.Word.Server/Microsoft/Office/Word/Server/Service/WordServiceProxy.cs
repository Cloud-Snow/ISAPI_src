using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.ConversionServices;
using Microsoft.Office.ConversionServices.Service;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Word.Server.Service;

/// <summary>Represents a proxy that can be used to communicate with the <see cref="T:Microsoft.Office.Word.Server.Service.WordService" />.</summary>
[Guid("C089088D-9820-4D03-83EF-12C77CEEBC7D")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SupportedServiceApplication("A6F8A2FD-E074-4D54-A5AB-70CD9791B22D", "1.0.0.0", typeof(WordServiceApplicationProxy))]
public sealed class WordServiceProxy : SPIisWebServiceProxy, IServiceProxyAdministration, IFormattable
{
	/// <summary>Gets a value specifying the object's type name.</summary>
	/// <value>A string specifying the type name for the object, used in Central Administration to show the object's type.</value>
	public override string TypeName => ResourceHelper.GetString(LocStringId.WordServiceProxyTypeName);

	/// <summary>For internal use only.</summary>
	public WordServiceProxy()
	{
	}

	internal WordServiceProxy(string name, SPFarm farm)
		: base(farm)
	{
		Log.TraceTag(1832024426u, Log.Category.ServiceInit, Log.Level.Info, "Creating new service proxy on Farm '{0}'", farm.Name);
	}

	/// <summary>Creates a new service application proxy. If the service application proxy already exists, the existing <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplicationProxy" /> will be returned.</summary>
	/// <param name="serviceApplicationProxyType">A <see cref="T:System.Type" /> representing the type of the new service application proxy.</param>
	/// <param name="name">A string representing the name of the new service application proxy.</param>
	/// <param name="serviceApplicationUri">A <see cref="T:System.Uri" /> representing the address of the new service application proxy.</param>
	/// <param name="provisioningContext">An <see cref="Microsoft.SharePoint.Administration.SPServiceProvisioningContext" /> representing default provisioning parameters for the new service application proxy.</param>
	/// <returns>A <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplicationProxy" />.</returns>
	/// <remarks>This method returns an existing instance if one has already been created with the specified name.</remarks>
	public SPServiceApplicationProxy CreateProxy(Type serviceApplicationProxyType, string name, Uri serviceApplicationUri, SPServiceProvisioningContext provisioningContext)
	{
		if (serviceApplicationProxyType != typeof(WordServiceApplicationProxy))
		{
			throw new ArgumentException(ResourceHelper.GetString(LocStringId.ServiceAppProxyTypeNotSupported), "serviceApplicationProxyType");
		}
		if (serviceApplicationUri == null)
		{
			throw new ArgumentNullException("serviceApplicationUri");
		}
		Log.TraceTag(1832024427u, Log.Category.ServiceInit, Log.Level.Verbose, "Creating or returning new service application proxy '{0}'", name);
		WordServiceApplicationProxy wordServiceApplicationProxy = FindProxy(name, throwIfNotFound: false);
		if (wordServiceApplicationProxy != null)
		{
			Log.TraceTag(1832024428u, Log.Category.ServiceInit, Log.Level.Verbose, "{0:T} already exists", wordServiceApplicationProxy);
			return wordServiceApplicationProxy;
		}
		wordServiceApplicationProxy = ConversionServiceApplicationProxy.Create(name, this, serviceApplicationUri);
		if (wordServiceApplicationProxy != null)
		{
			Log.TraceTag(1832024429u, Log.Category.ServiceInit, Log.Level.Info, "Created {0:T}", wordServiceApplicationProxy);
		}
		else
		{
			Log.TraceTag(1832024430u, Log.Category.ServiceInit, Log.Level.Error, "Failed to create service application proxy '{0}'", name);
		}
		return wordServiceApplicationProxy;
	}

	/// <summary>Gets a description of the specified service application proxy type.</summary>
	/// <param name="serviceApplicationProxyType">A <see cref="T:System.Type" /> representing the type of the new service application proxy.</param>
	/// <returns>The <see cref="T:Microsoft.SharePoint.Administration.SPPersistedTypeDescription" />.</returns>
	public SPPersistedTypeDescription GetProxyTypeDescription(Type serviceApplicationProxyType)
	{
		if (serviceApplicationProxyType != typeof(WordServiceApplicationProxy))
		{
			throw new ArgumentException(ResourceHelper.GetString(LocStringId.ServiceAppProxyTypeNotSupported), "serviceApplicationProxyType");
		}
		return new SPPersistedTypeDescription(ResourceHelper.GetString(LocStringId.ServiceAppProxyTypeName), ResourceHelper.GetString(LocStringId.ServiceAppProxyTypeDescription));
	}

	/// <summary>Gets the service application proxy types supported by the service.</summary>
	/// <returns>An Array containing the <see cref="T:System.Type" /> values supported by <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplicationProxy" />.</returns>
	public Type[] GetProxyTypes()
	{
		return new Type[1] { typeof(WordServiceApplicationProxy) };
	}

	internal static WordServiceProxy FindServiceProxy(SPFarm farm, bool throwIfNotFound)
	{
		Log.TraceTag(1832024431u, Log.Category.ServiceInit, Log.Level.Verbose, "{0:T}: Finding the {1}", "Proxy", "Proxy");
		string errorString;
		WordServiceProxy wordServiceProxy = FindServiceProxyCore(farm, out errorString);
		if (wordServiceProxy == null && throwIfNotFound)
		{
			throw new InvalidOperationException(errorString);
		}
		return wordServiceProxy;
	}

	internal WordServiceApplicationProxy FindProxy(string name, bool throwIfNotFound)
	{
		Log.TraceTag(1832024432u, Log.Category.ServiceInit, Log.Level.Verbose, "{0:T}: Finding the {1}", this, "Proxy");
		string errorString;
		WordServiceApplicationProxy wordServiceApplicationProxy = FindProxyCore(name, out errorString);
		if (wordServiceApplicationProxy == null && throwIfNotFound)
		{
			throw new InvalidOperationException(errorString);
		}
		return wordServiceApplicationProxy;
	}

	internal WordServiceApplicationProxy FindProxy(Guid id, bool throwIfNotFound)
	{
		Log.TraceTag(1832024433u, Log.Category.ServiceInit, Log.Level.Verbose, "{0:T}: Finding the {1}", this, "Proxy");
		string errorString;
		WordServiceApplicationProxy wordServiceApplicationProxy = FindProxyCore(id, out errorString);
		if (wordServiceApplicationProxy == null && throwIfNotFound)
		{
			throw new InvalidOperationException(errorString);
		}
		return wordServiceApplicationProxy;
	}

	internal static WordServiceProxy FindServiceProxyCore(SPFarm farm, out string errorString)
	{
		WordServiceProxy value = farm.ServiceProxies.GetValue<WordServiceProxy>();
		if (value != null)
		{
			errorString = null;
		}
		else
		{
			errorString = ResourceHelper.FormatString(LocStringId.ServiceProxyNotFound_Farm, farm);
		}
		return value;
	}

	internal WordServiceApplicationProxy FindProxyCore(string name, out string errorString)
	{
		WordServiceApplicationProxy value = ApplicationProxies.GetValue<WordServiceApplicationProxy>(name);
		if (value != null)
		{
			errorString = null;
		}
		else
		{
			errorString = ResourceHelper.FormatString(LocStringId.ServiceAppProxyNotFound_Name, name);
		}
		return value;
	}

	internal WordServiceApplicationProxy FindProxyCore(Guid id, out string errorString)
	{
		WordServiceApplicationProxy value = ApplicationProxies.GetValue<WordServiceApplicationProxy>(id);
		if (value != null)
		{
			errorString = null;
		}
		else
		{
			errorString = ResourceHelper.FormatString(LocStringId.ServiceAppProxyNotFound_Id, id);
		}
		return value;
	}

	public override SPAdministrationLink GetCreateProxyLink(Type serviceApplicationProxyType)
	{
		return null;
	}

	public string ToString(string format, IFormatProvider formatProvider)
	{
		return this.ToFixedTraceString(format, "Proxy", formatProvider);
	}
}
