using System;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.WebService;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class MethodInstanceStruct
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public uint id;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string name;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public uint methodId;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public uint returnTypeDescriptorId;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public MethodInstanceType methodInstanceType;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public int[] lcids;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string[] localizedNames;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string[] propertyNames;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string[] propertyTypes;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string[] propertyValues;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public MethodInstanceStruct()
	{
	}
}
