using System.Collections.ObjectModel;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Enables custom types of non-database content components to be protected by Volume Shadow Service. </summary>
[Guid("90D39685-EA0E-47a9-8924-F95CA6B84A61")]
[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPVssDiscoveryHelper : SPPersistedObject
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPVssDiscoveryHelper" /> class. </summary>
	public SPVssDiscoveryHelper()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPVssDiscoveryHelper" /> class by using the specified name.  </summary>
	/// <param name="name">The name of the persisting <see cref="T:Microsoft.SharePoint.Administration.Backup.SPVssDiscoveryHelper" /> object.</param>
	protected SPVssDiscoveryHelper(string name)
		: base(name, SPFarm.Local)
	{
	}

	/// <summary>Returns a collection of objects that provide information about custom content components that is needed by the Windows SharePoint Services VSS Writer service.</summary>
	/// <returns>A <see cref="T:System.Collections.ObjectModel.Collection" />&lt;<see cref="T:Microsoft.SharePoint.Administration.Backup.SPVssComponentDefinition" />&gt;, each of whose members provides information about a different non-database custom content component. </returns>
	public virtual Collection<SPVssComponentDefinition> Run()
	{
		return null;
	}

	internal bool TestVss()
	{
		object[,] components = SPWriterServiceInstance.OnIdentify();
		SPWriterServiceInstance.OnPreBackup(components);
		SPWriterServiceInstance.OnPostRestore(components, bForceReattachDb: true);
		return true;
	}
}
