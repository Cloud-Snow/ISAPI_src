using System;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataAccess;
using Microsoft.Office.Server.ApplicationRegistry.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Describes how to call a method. A MethodInstance object is a reference to a method, plus the default values for the parameters. </summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class MethodInstance : AccessControlledMetadataObject
{
	internal const string MethodIdFieldName = "methodId";

	internal const string ReturnTypeDescriptorIdFieldName = "returnTypeDescriptorId";

	internal const string MethodInstanceTypeFieldName = "methodInstanceType";

	private static IMethodInstanceMaterializer methodInstanceMaterializer = MaterializerFactory.CreateMethodInstanceMaterializer();

	private static IMethodMaterializer methodMaterializer = MaterializerFactory.CreateMethodMaterializer();

	private static ITypeDescriptorMaterializer typeDescriptorMaterializer = MaterializerFactory.CreateTypeDescriptorMaterializer();

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private MethodInstanceType methodInstanceType;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private uint returnTypeDescriptorId;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private uint methodId;

	/// <summary>Gets the type of the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> object.</summary>
	/// <returns>Can be Finder, GenericInvoker, IdEnumerator, Scalar, SpecificFinder, AccessChecker, or ViewAccessor.</returns>
	public MethodInstanceType MethodInstanceType => methodInstanceType;

	internal MethodInstance()
	{
		Initialize();
	}

	/// <summary>Gets a <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> object given its ID.</summary>
	/// <returns>A MethodInstance object.</returns>
	/// <param name="methodInstanceId">The ID of the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> object.</param>
	public static MethodInstance GetById(uint methodInstanceId)
	{
		return (MethodInstance)methodInstanceMaterializer.GetById(methodInstanceId);
	}

	/// <summary>Gets the method this <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> object belongs to.</summary>
	/// <returns>A Method object.</returns>
	public Method GetMethod()
	{
		return (Method)methodMaterializer.GetById(methodId);
	}

	/// <summary>Gets the filters associated with this <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> object.</summary>
	/// <returns>A FilterCollection object.</returns>
	public FilterCollection GetFilters()
	{
		return GetMethod().GetFilters(this);
	}

	/// <summary>Gets the return type descriptor for this <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> object.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.TypeDescriptor" /> object.</returns>
	public TypeDescriptor GetReturnTypeDescriptor()
	{
		return (TypeDescriptor)typeDescriptorMaterializer.GetById(returnTypeDescriptorId);
	}

	/// <summary>Initializes a <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> object.</summary>
	protected new void Initialize()
	{
		methodId = 0u;
		returnTypeDescriptorId = 0u;
		methodInstanceType = MethodInstanceType.GenericInvoker;
	}
}
