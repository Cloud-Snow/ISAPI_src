using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.Infrastructure;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Represents the shared entity state information for an entity's instances.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SharedEntityState
{
	private Entity targetEntity;

	private TypeDescriptor rootTypeDescriptor;

	private Parameter rootTypeDescriptorParameter;

	private TypeDescriptorCollection childTypeDescriptors;

	private LobSystem lobSystem;

	private LobSystemInstance lobSystemInstance;

	private TypeDescriptorCollection targetEntityIdentifierTypeDescriptors;

	private DataTable entityInstanceTableFormat;

	private IDictionary<string, MemberInfo> reflectionMembers;

	private IDictionary<string, TypeDescriptorCollection> typeDescriptors;

	private IDictionary<string, object> renderers;

	private bool complexFormattingEnabled;

	/// <summary>Gets the target entity for the entity instance.</summary>
	/// <returns>An Entity object that represents the target entity for the entity instance.</returns>
	public Entity TargetEntity => targetEntity;

	/// <summary>Gets the root type descriptor of the entity instance.</summary>
	/// <returns>A TypeDescriptor object representing the type of the instance.</returns>
	public TypeDescriptor RootTypeDescriptor => rootTypeDescriptor;

	/// <summary>Gets the parameter of the root type descriptor of the entity instance.</summary>
	/// <returns>A Parameter object representing the parameter of the instance.</returns>
	public Parameter RootTypeDescriptorParameter => rootTypeDescriptorParameter;

	internal bool IsSampleObjectSet => reflectionMembers != null;

	internal IDictionary<string, MemberInfo> MemberInfoDictionary
	{
		get
		{
			if (reflectionMembers == null)
			{
				throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_SharedEntityState_cs5));
			}
			return reflectionMembers;
		}
	}

	/// <summary>Gets a list of type descriptors of the members contained in the entity.</summary>
	/// <returns>A dictionary of type descriptors of the members in the entity.</returns>
	public IDictionary<string, TypeDescriptorCollection> MemberTypeDescriptorDictionary => typeDescriptors;

	/// <summary>Gets a list of members that are contained in the entity.</summary>
	/// <returns>A dictionary of members in the entity.</returns>
	public IDictionary<string, object> MemberRendererDictionary => renderers;

	/// <summary>Gets the child type descriptors contained in the instances.</summary>
	/// <returns>A TypeDescriptorCollection object that contains the child type descriptors.</returns>
	public TypeDescriptorCollection ChildTypeDescriptors
	{
		get
		{
			if (childTypeDescriptors == null)
			{
				childTypeDescriptors = RootTypeDescriptor.GetChildTypeDescriptors();
			}
			return childTypeDescriptors;
		}
	}

	/// <summary>Gets the LobSystem object of the entity instances.</summary>
	/// <returns>An LobSystem object representing the LobSystem  of the entity instances.</returns>
	public LobSystem LobSystem => lobSystem;

	/// <summary>Gets the LobSystemInstance of the entity instances.</summary>
	/// <returns>An LOBSystem object representing the LOBSystemInstance of the entity instances.</returns>
	public LobSystemInstance LobSystemInstance => lobSystemInstance;

	/// <summary>Gets the type of the entity instance—database or Web service.</summary>
	/// <returns>? enum values</returns>
	public Type SystemSpecificEntityInstanceType => lobSystem.SystemEntityType;

	/// <summary>Gets the shared entity state information as a DataTable object.</summary>
	/// <returns>A DataTable object containing the shared entity state information.</returns>
	public DataTable DataTableForm
	{
		get
		{
			if (entityInstanceTableFormat == null)
			{
				entityInstanceTableFormat = CreatePrototypeAdoDataTable(RootTypeDescriptor, complexFormattingEnabled);
			}
			return entityInstanceTableFormat;
		}
	}

	/// <summary>Gets the type descriptors for the identifiers in the target entity for the entity instance.</summary>
	/// <returns>A list of identifier type descriptors.</returns>
	public IEnumerator<TypeDescriptor> TargetEntityIdentifierTypeDescriptors
	{
		get
		{
			if (targetEntityIdentifierTypeDescriptors == null)
			{
				targetEntityIdentifierTypeDescriptors = new TypeDescriptorCollection();
				TypeDescriptorCollection typeDescriptorsWithIdentifiers = rootTypeDescriptor.GetTypeDescriptorsWithIdentifiers();
				foreach (TypeDescriptor item in typeDescriptorsWithIdentifiers)
				{
					if (item.GetIdentifier().GetEntity().Id == targetEntity.Id)
					{
						targetEntityIdentifierTypeDescriptors.Add(item);
					}
				}
			}
			return targetEntityIdentifierTypeDescriptors.GetEnumerator();
		}
	}

	internal SharedEntityState(Entity targetEntity, TypeDescriptor rootTypeDescriptor, LobSystemInstance lobSystemInstance)
	{
		if (targetEntity == null)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_SharedEntityState_cs0), "targetEntity");
		}
		if (rootTypeDescriptor == null)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_SharedEntityState_cs1), "rootTypeDescriptor");
		}
		this.targetEntity = targetEntity;
		this.rootTypeDescriptor = rootTypeDescriptor;
		rootTypeDescriptorParameter = rootTypeDescriptor.GetParameter();
		childTypeDescriptors = null;
		lobSystem = targetEntity.GetLobSystem();
		this.lobSystemInstance = lobSystemInstance;
		targetEntityIdentifierTypeDescriptors = null;
		entityInstanceTableFormat = null;
		NamedPropertyDictionary properties = this.rootTypeDescriptor.GetProperties();
		if (properties.ContainsKey("ComplexFormatting"))
		{
			SetupComplexFormatting();
			complexFormattingEnabled = true;
		}
	}

	internal void SetSampleAdapterObject(object adapterObject)
	{
		if (!(adapterObject is DataRow) && !rootTypeDescriptorParameter.TypeReflector.GetDotNetType(rootTypeDescriptor).Equals(adapterObject.GetType()))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_SharedEntityState_cs2), "adapterObject");
		}
		if (reflectionMembers != null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_SharedEntityState_cs3));
		}
		reflectionMembers = new Dictionary<string, MemberInfo>(ChildTypeDescriptors.Count);
		Type type = adapterObject.GetType();
		foreach (TypeDescriptor childTypeDescriptor in ChildTypeDescriptors)
		{
			MemberInfo memberInfo = Util.ProbeType(type, childTypeDescriptor.Name, BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic);
			if (memberInfo != null)
			{
				reflectionMembers[childTypeDescriptor.Name] = memberInfo;
				continue;
			}
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_SharedEntityState_cs4), new object[1] { childTypeDescriptor.Name }), "adapterObject");
		}
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="rootTypeDescriptor"></param>
	/// <param name="complexFormatting"></param>
	protected virtual DataTable CreatePrototypeAdoDataTable(TypeDescriptor rootTypeDescriptor, bool complexFormatting)
	{
		DataTable dataTable = new DataTable(TargetEntity.Name);
		dataTable.Locale = CultureInfo.InvariantCulture;
		TypeDescriptorCollection typeDescriptorCollection = ChildTypeDescriptors;
		foreach (TypeDescriptor item in typeDescriptorCollection)
		{
			Type type = null;
			NamedPropertyDictionary properties = item.GetProperties();
			type = ((!complexFormatting || (!properties.ContainsKey("FormatString") && !properties.ContainsKey("RendererDefinition"))) ? rootTypeDescriptorParameter.TypeReflector.GetDotNetType(item) : typeof(string));
			if (type.IsGenericType && type.GetGenericTypeDefinition() == typeof(Nullable<>))
			{
				type = type.GetGenericArguments()[0];
			}
			DataColumn column = new DataColumn(item.Name, type);
			dataTable.Columns.Add(column);
		}
		return dataTable;
	}

	private void SetupComplexFormatting()
	{
		typeDescriptors = new Dictionary<string, TypeDescriptorCollection>(ChildTypeDescriptors.Count);
		renderers = new Dictionary<string, object>(ChildTypeDescriptors.Count);
		foreach (TypeDescriptor childTypeDescriptor in ChildTypeDescriptors)
		{
			typeDescriptors[childTypeDescriptor.Name] = childTypeDescriptor.GetLeaves();
			NamedPropertyDictionary properties = childTypeDescriptor.GetProperties();
			if (properties.ContainsKey("FormatString"))
			{
				if (!(properties["FormatString"] is string))
				{
					throw new InvalidMetadataPropertyException("FormatString", childTypeDescriptor.Name, typeof(TypeDescriptor));
				}
				renderers[childTypeDescriptor.Name] = properties["FormatString"];
			}
			else
			{
				if (!properties.ContainsKey("RendererDefinition"))
				{
					continue;
				}
				if (!(properties["RendererDefinition"] is string))
				{
					throw new InvalidMetadataPropertyException("RendererDefinition", childTypeDescriptor.Name, typeof(TypeDescriptor));
				}
				try
				{
					string text = (string)properties["RendererDefinition"];
					string[] array = text.Split('!');
					if (array.Length != 2)
					{
						array = new string[2] { "", text };
					}
					Type type = Type.GetType(array[1].Trim(), throwOnError: true);
					MethodInfo method = type.GetMethod(array[0].Trim(), BindingFlags.Static | BindingFlags.Public);
					renderers[childTypeDescriptor.Name] = method;
				}
				catch (Exception inner)
				{
					throw new InvalidMetadataPropertyException(null, inner, "RendererDefinition", childTypeDescriptor.Name, typeof(TypeDescriptor));
				}
			}
		}
	}
}
