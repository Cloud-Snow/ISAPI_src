using System;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.Office.Server.ApplicationRegistry.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.SystemSpecific.Db;

/// <summary>Represents an adapter-specific database entity instance.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class DbEntityInstance : AbstractEntityInstance
{
	/// <param name="sharedEntityState"></param>
	/// <param name="adapterObject"></param>
	public DbEntityInstance(SharedEntityState sharedEntityState, object adapterObject)
		: base(sharedEntityState, adapterObject)
	{
	}

	/// <param name="entity"></param>
	/// <param name="rootTypeDescriptor"></param>
	/// <param name="adapterObject"></param>
	/// <param name="lobSystemInstance"></param>
	public DbEntityInstance(Entity entity, TypeDescriptor rootTypeDescriptor, object adapterObject, LobSystemInstance lobSystemInstance)
		: base(entity, rootTypeDescriptor, adapterObject, lobSystemInstance)
	{
	}

	/// <param name="methodInstance"></param>
	/// <param name="identifierValues"></param>
	/// <param name="lobSystemInstance"></param>
	public DbEntityInstance(MethodInstance methodInstance, object[] identifierValues, LobSystemInstance lobSystemInstance)
		: base(methodInstance, identifierValues, lobSystemInstance)
	{
	}
}
