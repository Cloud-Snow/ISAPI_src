using System;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>This class is reserved for future use.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISystemUtility
{
	/// <summary>Executes a static method.</summary>
	/// <param name="mi"></param>
	/// <param name="si"></param>
	/// <param name="args"></param>
	void ExecuteStatic(MethodInstance mi, LobSystemInstance si, ref object[] args);
}
