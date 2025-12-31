using System.Collections.Generic;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Base abstract class that can be overridden to trap the activation, deactivation, installation, or uninstallation of a Feature. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPFeatureReceiver
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFeatureReceiver" /> class.</summary>
	public SPFeatureReceiver()
	{
	}

	internal static Assembly LoadAssembly(string assemblyName)
	{
		return Assembly.Load(assemblyName);
	}

	/// <summary>Occurs after a Feature is activated.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPFeatureReceiverProperties" /> object that represents the properties of the event.</param>
	public virtual void FeatureActivated(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>Occurs when a Feature is deactivated.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPFeatureReceiverProperties" /> object that represents the properties of the event.</param>
	public virtual void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>Occurs after a Feature is installed.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPFeatureReceiverProperties" /> object that represents the properties of the event.</param>
	public virtual void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	/// <summary>Occurs when a Feature is uninstalled.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPFeatureReceiverProperties" /> object that represents the properties of the event.</param>
	public virtual void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	public virtual void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
	}
}
