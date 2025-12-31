using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.ConversionServices;
using Microsoft.Office.ConversionServices.Service;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Health;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Word.Server.Service;

/// <summary>Represents the service as installed on the farm.</summary>
[Guid("04724CFC-FD2B-4FAE-B23F-A2EB1F45B986")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class WordService : SPIisWebService, IServiceAdministration, IFormattable
{
	[Persisted]
	private bool m_healthRulesRegistered;

	/// <summary>Gets a value specifying the object's type name.</summary>
	/// <value>A string specifying the type name for the object, used in Central Administration to show the object's type.</value>
	public override string TypeName => ResourceHelper.GetString(LocStringId.WordServiceTypeName);

	public override string Description => ResourceHelper.GetString(LocStringId.WordServiceDescription);

	/// <summary>For internal use only.</summary>
	public WordService()
	{
	}

	/// <summary>Creates a new instance of the <see cref="T:Microsoft.Office.Word.Server.Service.WordService" /> on a farm.</summary>
	/// <param name="name">Not used.</param>
	/// <param name="farm">An SPFarm representing the server farm on which the service is created.</param>
	public WordService(string name, SPFarm farm)
		: base(farm)
	{
		if (farm != null)
		{
			Log.TraceTag(1832024181u, Log.Category.ServiceInit, Log.Level.Info, "Creating new service Farm '{0}'", farm);
		}
	}

	/// <summary>Creates a new service application. If the service application already exists, the existing <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplication" /> will be returned.</summary>
	/// <param name="name">A string representing the name of the new service application.</param>
	/// <param name="serviceApplicationType">A <see cref="T:System.Type" /> representing the type of the new service application.</param>
	/// <param name="provisioningContext">An <see cref="Microsoft.SharePoint.Administration.SPServiceProvisioningContext" /> representing default provisioning parameters for the new service application.</param>
	/// <returns>A <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplication" />.</returns>
	/// <remarks>This method returns an existing instance if one has already been created with the specified name.</remarks>
	public SPServiceApplication CreateApplication(string name, Type serviceApplicationType, SPServiceProvisioningContext provisioningContext)
	{
		if (provisioningContext == null)
		{
			throw new ArgumentNullException("provisioningContext");
		}
		if (serviceApplicationType != typeof(WordServiceApplication))
		{
			throw new ArgumentException(ResourceHelper.GetString(LocStringId.ServiceAppTypeNotSupported), "serviceApplicationType");
		}
		Log.TraceTag(1832024182u, Log.Category.ServiceInit, Log.Level.Verbose, "Creating or returning service application named '{0}'", name);
		WordServiceApplication wordServiceApplication = FindApplication(name, throwIfNotFound: false);
		if (wordServiceApplication != null)
		{
			Log.TraceTag(1832024183u, Log.Category.ServiceInit, Log.Level.Verbose, "{0:T} already exists", wordServiceApplication);
			return wordServiceApplication;
		}
		SPDatabaseParameters dbParams = SPDatabaseParameters.CreateParameters(ResourceHelper.GetString(LocStringId.DefaultDatabaseName), SPDatabaseParameterOptions.GenerateUniqueName);
		wordServiceApplication = ConversionServiceApplication.Create(name, this, dbParams, provisioningContext.IisWebServiceApplicationPool);
		if (wordServiceApplication != null)
		{
			Log.TraceTag(1832024184u, Log.Category.ServiceInit, Log.Level.Info, "Creation of {0:T} succeeded", wordServiceApplication);
		}
		else
		{
			Log.TraceTag(1832024185u, Log.Category.ServiceInit, Log.Level.Error, "Failed to create service appliction '{0}'", name);
		}
		return wordServiceApplication;
	}

	/// <summary>Creates a new service application proxy. If the service application proxy already exists, the existing <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplicationProxy" /> will be returned.</summary>
	/// <param name="name">A string representing the name of the new service application proxy.</param>
	/// <param name="serviceApplication">A <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplication" /> representing the service application to which the proxy is added.</param>
	/// <param name="provisioningContext">An <see cref="Microsoft.SharePoint.Administration.SPServiceProvisioningContext" /> representing default provisioning parameters for the new service application proxy.</param>
	/// <returns>A <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplicationProxy" />.</returns>
	/// <remarks>This method returns an existing instance if one has already been created with the specified name.</remarks>
	public SPServiceApplicationProxy CreateProxy(string name, SPServiceApplication serviceApplication, SPServiceProvisioningContext provisioningContext)
	{
		if (serviceApplication == null)
		{
			throw new ArgumentNullException("serviceApplication");
		}
		WordServiceApplication wordServiceApplication = serviceApplication as WordServiceApplication;
		if (wordServiceApplication == null)
		{
			throw new ArgumentException(ResourceHelper.GetString(LocStringId.ServiceAppTypeNotSupported), "serviceApplication");
		}
		Log.TraceTag(1832024186u, Log.Category.ServiceInit, Log.Level.Verbose, "Creating or returning service application proxy named '{0}' for {1:T}", name, wordServiceApplication);
		WordServiceProxy wordServiceProxy = WordServiceProxy.FindServiceProxy(serviceApplication.Farm, throwIfNotFound: false);
		if (wordServiceProxy == null)
		{
			wordServiceProxy = new WordServiceProxy(string.Empty, serviceApplication.Farm);
			wordServiceProxy.Update();
		}
		Log.TraceTag(1832024368u, Log.Category.ServiceInit, Log.Level.Verbose, "Using {0:T}", wordServiceProxy);
		WordServiceApplicationProxy wordServiceApplicationProxy = wordServiceProxy.FindProxy(name, throwIfNotFound: false);
		if (wordServiceApplicationProxy != null)
		{
			Log.TraceTag(1832024369u, Log.Category.ServiceInit, Log.Level.Info, "{0:T} already exists", wordServiceApplicationProxy);
			return wordServiceApplicationProxy;
		}
		wordServiceApplicationProxy = ConversionServiceApplicationProxy.Create(name, wordServiceProxy, wordServiceApplication.Uri);
		if (wordServiceApplicationProxy == null)
		{
			Log.TraceTag(1832024370u, Log.Category.ServiceInit, Log.Level.Error, "Failed to create service application proxy '{0}'", name);
		}
		else
		{
			Log.TraceTag(1832024371u, Log.Category.ServiceInit, Log.Level.Verbose, "Creation of {0:T} succeeded", wordServiceApplicationProxy);
		}
		return wordServiceApplicationProxy;
	}

	/// <summary>Gets the description of the specified service application type.</summary>
	/// <param name="serviceApplicationType">A <see cref="T:System.Type" /> representing the type of the service application.</param>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.SPPersistedTypeDescription" />.</returns>
	public SPPersistedTypeDescription GetApplicationTypeDescription(Type serviceApplicationType)
	{
		if (serviceApplicationType != typeof(WordServiceApplication))
		{
			throw new ArgumentException(ResourceHelper.GetString(LocStringId.ServiceAppTypeNotSupported), "serviceApplicationType");
		}
		return new SPPersistedTypeDescription(ResourceHelper.GetString(LocStringId.DefaultServiceAppName), ResourceHelper.GetString(LocStringId.ServiceAppTypeDescription));
	}

	/// <summary>Gets the service application types supported by the service.</summary>
	/// <returns>An array containing the <see cref="T:System.Type" /> values supported by <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplication" />.</returns>
	public Type[] GetApplicationTypes()
	{
		return new Type[1] { typeof(WordServiceApplication) };
	}

	/// <summary>Gets the URL for the administrative UI used to create a new service application.</summary>
	/// <param name="serviceApplicationType">A <see cref="T:System.Type" /> representing the type of the service application.</param>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPAdministrationLink" /> object.</returns>
	public override SPAdministrationLink GetCreateApplicationLink(Type serviceApplicationType)
	{
		return Helper.GetCreateLink();
	}

	internal static WordService FindService(SPFarm farm, bool throwIfNotFound)
	{
		Log.TraceTag(1832024372u, Log.Category.ServiceInit, Log.Level.Verbose, "{0:T}: Finding the {1}", "Service", "Service");
		string errorString;
		WordService wordService = FindServiceCore(farm, out errorString);
		if (wordService == null && throwIfNotFound)
		{
			throw new InvalidOperationException(errorString);
		}
		return wordService;
	}

	internal WordServiceApplication FindApplication(string name, bool throwIfNotFound)
	{
		Log.TraceTag(1832024373u, Log.Category.ServiceInit, Log.Level.Verbose, "{0:T}: Finding the {1}", this, "App");
		string errorString;
		WordServiceApplication wordServiceApplication = FindApplicationCore(name, out errorString);
		if (wordServiceApplication == null && throwIfNotFound)
		{
			throw new InvalidOperationException(errorString);
		}
		return wordServiceApplication;
	}

	internal WordServiceApplication FindApplication(Guid id, bool throwIfNotFound)
	{
		Log.TraceTag(1832024374u, Log.Category.ServiceInit, Log.Level.Verbose, "{0:T}: Finding the {1}", this, "App");
		string errorString;
		WordServiceApplication wordServiceApplication = FindApplicationCore(id, out errorString);
		if (wordServiceApplication == null && throwIfNotFound)
		{
			throw new InvalidOperationException(errorString);
		}
		return wordServiceApplication;
	}

	internal WordServiceApplication FindApplication(Func<WordServiceApplication, bool> predicate, bool throwIfNotFound)
	{
		Log.TraceTag(1832024375u, Log.Category.ServiceInit, Log.Level.Verbose, "{0:T}: Finding the {1}", this, "App");
		string errorString;
		WordServiceApplication wordServiceApplication = FindApplicationCore(predicate, out errorString);
		if (wordServiceApplication == null && throwIfNotFound)
		{
			throw new InvalidOperationException(errorString);
		}
		return wordServiceApplication;
	}

	internal static WordService FindServiceCore(SPFarm farm, out string errorString)
	{
		WordService value = farm.Services.GetValue<WordService>();
		if (value != null)
		{
			errorString = null;
		}
		else
		{
			errorString = ResourceHelper.FormatString(LocStringId.ServiceNotFound_Farm, farm);
		}
		return value;
	}

	internal WordServiceApplication FindApplicationCore(string name, out string errorString)
	{
		WordServiceApplication value = base.Applications.GetValue<WordServiceApplication>(name);
		if (value != null)
		{
			errorString = null;
		}
		else
		{
			errorString = ResourceHelper.FormatString(LocStringId.ServiceAppNotFound_Name, name);
		}
		return value;
	}

	internal WordServiceApplication FindApplicationCore(Guid id, out string errorString)
	{
		WordServiceApplication value = base.Applications.GetValue<WordServiceApplication>(id);
		if (value != null)
		{
			errorString = null;
		}
		else
		{
			errorString = ResourceHelper.FormatString(LocStringId.ServiceAppNotFound_Id, id);
		}
		return value;
	}

	internal WordServiceApplication FindApplicationCore(Func<WordServiceApplication, bool> predicate, out string errorString)
	{
		if (predicate == null)
		{
			throw new ArgumentNullException("predicate");
		}
		IEnumerable<WordServiceApplication> enumerable = base.Applications.OfType<WordServiceApplication>().Where(predicate);
		if (enumerable != null && enumerable.Count() == 1)
		{
			errorString = null;
			return enumerable.First();
		}
		errorString = ResourceHelper.GetString(LocStringId.ServiceAppNotFound);
		return null;
	}

	public string ToString(string format, IFormatProvider formatProvider)
	{
		return this.ToFixedTraceString(format, "Service", formatProvider);
	}

	internal void RegisterHealthRules()
	{
		if (m_healthRulesRegistered)
		{
			Log.TraceTag(1832024376u, Log.Category.ServiceInit, Log.Level.Verbose, "{0:T}: Health analysis rules already registered", this);
		}
		Log.TraceTag(1832024377u, Log.Category.ServiceInit, Log.Level.Info, "{0:T}: Registering health analysis rules", this);
		SPHealthAnalyzer.RegisterRules(Assembly.GetExecutingAssembly());
		m_healthRulesRegistered = true;
		Update();
		Log.TraceTag(1832024417u, Log.Category.ServiceInit, Log.Level.Info, "{0:T}: Health analysis rules registered", this);
	}

	internal void UnregisterHealthRules()
	{
		if (!m_healthRulesRegistered)
		{
			Log.TraceTag(1832024418u, Log.Category.ServiceInit, Log.Level.Verbose, "{0:T}: Health analysis rules not registered", this);
			return;
		}
		if (base.Applications.Count > 1)
		{
			Log.TraceTag(1832024419u, Log.Category.ServiceInit, Log.Level.Verbose, "{0:T}: Not unregistering health analysis rules because there is more than one service app in the service", this);
			return;
		}
		Log.TraceTag(1832024420u, Log.Category.ServiceInit, Log.Level.Info, "{0:T}: Unregistering health analysis rules", this);
		SPHealthAnalyzer.UnregisterRules(Assembly.GetExecutingAssembly());
		m_healthRulesRegistered = false;
		Update();
		Log.TraceTag(1832024421u, Log.Category.ServiceInit, Log.Level.Info, "{0:T}: Health analysis rules unregistered", this);
	}
}
