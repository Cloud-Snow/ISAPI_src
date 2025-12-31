using System;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.Infrastructure;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataAccess;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents the in, inout, out and return parameters of each method.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class Parameter : MetadataObject
{
	internal const string MethodIdFieldName = "methodId";

	internal const string RootTypeDescriptorIdFieldName = "rootTypeDescriptorId";

	internal const string OrdinalNumberFieldName = "ordinalNumber";

	internal const string DirectionFieldName = "direction";

	internal const string TypeReflectorFieldName = "typeReflector";

	private static IMethodMaterializer methodMaterializer = MaterializerFactory.CreateMethodMaterializer();

	private static IParameterMaterializer parameterMaterializer = MaterializerFactory.CreateParameterMaterializer();

	private static ITypeDescriptorMaterializer typeDescriptorMaterializer = MaterializerFactory.CreateTypeDescriptorMaterializer();

	private object syncRoot1 = new object();

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private byte ordinalNumber;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private DirectionType direction;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private ITypeReflector typeReflector;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private uint methodId;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private uint rootTypeDescriptorId;

	private uint rootTypeDescriptorCacheInvalidationStamp;

	/// <summary>Gets the direction of the parameter </summary>
	/// <returns>One of <paramref name="In" />, <paramref name="Out" />, <paramref name="InOut" />, or <paramref name="Return" />.</returns>
	public DirectionType Direction => direction;

	/// <summary>Gets the ordinal number of the parameter in the method signature.</summary>
	/// <returns>The ordinal number.</returns>
	public byte OrdinalNumber => ordinalNumber;

	/// <summary>Gets the TypeReflector object of the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.TypeDescriptor" /> object.</summary>
	/// <returns>An ITypeReflector object.</returns>
	public ITypeReflector TypeReflector => typeReflector;

	internal Parameter()
	{
		Initialize();
	}

	/// <summary>Gets a parameter given its ID.</summary>
	/// <returns>A Parameter object.</returns>
	/// <param name="metadataObjectId">The ID of the parameter.</param>
	public static Parameter GetById(uint metadataObjectId)
	{
		return (Parameter)parameterMaterializer.GetById(metadataObjectId);
	}

	/// <summary>Gets the method that this object is a parameter of.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Method" /> object.</returns>
	public Method GetMethod()
	{
		return (Method)methodMaterializer.GetById(methodId);
	}

	/// <summary>Returns the root type descriptor.</summary>
	/// <returns>The root TypeDescriptor object.</returns>
	public TypeDescriptor GetRootTypeDescriptor()
	{
		if (rootTypeDescriptorId == 0 || rootTypeDescriptorCacheInvalidationStamp != typeDescriptorMaterializer.CacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (rootTypeDescriptorId == 0 || rootTypeDescriptorCacheInvalidationStamp != typeDescriptorMaterializer.CacheInvalidationStamp)
				{
					rootTypeDescriptorId = typeDescriptorMaterializer.GetRootTypeDescriptorId(base.Id);
					rootTypeDescriptorCacheInvalidationStamp = typeDescriptorMaterializer.CacheInvalidationStamp;
				}
			}
		}
		return (TypeDescriptor)typeDescriptorMaterializer.GetById(rootTypeDescriptorId);
	}

	/// <summary>Creates an instance of this parameter with the default value associated with the specified method instance using the TypeReflector associated with the Parameter. </summary>
	/// <returns>An object representing the parameter instance.</returns>
	/// <param name="forMethodInstance">The <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> object.</param>
	public object CreateDefaultInstance(MethodInstance forMethodInstance)
	{
		if (forMethodInstance == null)
		{
			throw new ArgumentNullException("forMethodInstance");
		}
		if (Direction == DirectionType.Out || Direction == DirectionType.Return)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_Parameter_cs0));
		}
		if (forMethodInstance.GetMethod().Id == GetMethod().Id)
		{
			return CreateDefaultInstanceInternal(forMethodInstance);
		}
		throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_Parameter_cs1), "forMethodInstance");
	}

	internal object CreateDefaultInstanceInternal(MethodInstance forMethodInstance)
	{
		return TypeReflector.Instantiate(GetRootTypeDescriptor(), forMethodInstance);
	}

	/// <summary>Initializes a <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Parameter" /> object.</summary>
	protected new void Initialize()
	{
		methodId = 0u;
		rootTypeDescriptorId = 0u;
		typeReflector = null;
		direction = DirectionType.In;
		ordinalNumber = 0;
	}
}
