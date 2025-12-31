using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class SharedEntityState : MarshalByRefObject, ISharedEntityState
{
	private IEntity targetEntity;

	private ITypeDescriptor rootTypeDescriptor;

	private IParameter rootTypeDescriptorParameter;

	private ITypeDescriptorCollection childTypeDescriptors;

	private ILobSystem lobSystem;

	private ILobSystemInstance lobSystemInstance;

	private Microsoft.SharePoint.BusinessData.MetadataModel.Collections.TypeDescriptorCollection targetEntityIdentifierTypeDescriptors;

	private DataTable entityInstanceTableFormat;

	private IDictionary<string, ITypeDescriptorCollection> typeDescriptors;

	private IDictionary<string, object> renderers;

	private bool complexFormattingEnabled;

	private IMethodInstance methodInstance;

	private IDictionary<string, IList<FieldValueHelpers.DotNotationAction>> sharedDotNotationCache;

	internal IMethodInstance MethodInstance => methodInstance;

	public IEntity TargetEntity => targetEntity;

	public ITypeDescriptor RootTypeDescriptor => rootTypeDescriptor;

	public IParameter RootTypeDescriptorParameter => rootTypeDescriptorParameter;

	public IDictionary<string, ITypeDescriptorCollection> MemberTypeDescriptorDictionary => typeDescriptors;

	public IDictionary<string, object> MemberRendererDictionary => renderers;

	public ITypeDescriptorCollection ChildTypeDescriptors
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

	public ILobSystem LobSystem => lobSystem;

	public ILobSystemInstance LobSystemInstance => lobSystemInstance;

	public DataTable DataTableForm
	{
		get
		{
			if (entityInstanceTableFormat == null)
			{
				entityInstanceTableFormat = CreatePrototypeAdoDataTable(complexFormattingEnabled);
			}
			return entityInstanceTableFormat;
		}
	}

	public IEnumerator<ITypeDescriptor> TargetEntityIdentifierTypeDescriptors
	{
		get
		{
			if (targetEntityIdentifierTypeDescriptors == null)
			{
				targetEntityIdentifierTypeDescriptors = new Microsoft.SharePoint.BusinessData.MetadataModel.Collections.TypeDescriptorCollection();
				ITypeDescriptorCollection typeDescriptorsWithIdentifiers = ((ITypeDescriptorInternal)rootTypeDescriptor).GetTypeDescriptorsWithIdentifiers();
				foreach (ITypeDescriptor item in typeDescriptorsWithIdentifiers)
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

	internal IDictionary<string, IList<FieldValueHelpers.DotNotationAction>> DotNotationParserCache => sharedDotNotationCache;

	internal bool IsComplexFormattingEnabled => complexFormattingEnabled;

	internal SharedEntityState(IEntity targetEntity, IMethodInstance methodInstance, ILobSystemInstance lobSystemInstance)
	{
		if (targetEntity == null)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_SharedEntityState_cs0"), "targetEntity");
		}
		if (methodInstance == null)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_SharedEntityState_cs1"), "methodInstance");
		}
		this.targetEntity = targetEntity;
		this.methodInstance = methodInstance;
		ITypeDescriptor typeDescriptor = methodInstance.GetReturnTypeDescriptor();
		if (typeDescriptor.IsCollection && !typeDescriptor.IsLeaf())
		{
			typeDescriptor = typeDescriptor.GetChildTypeDescriptors()[0];
		}
		rootTypeDescriptor = typeDescriptor;
		rootTypeDescriptorParameter = rootTypeDescriptor.GetParameter();
		lobSystem = targetEntity.GetLobSystem();
		this.lobSystemInstance = lobSystemInstance;
		sharedDotNotationCache = new Dictionary<string, IList<FieldValueHelpers.DotNotationAction>>();
		INamedPropertyDictionary properties = rootTypeDescriptor.GetProperties();
		if (properties.ContainsKey("ComplexFormatting"))
		{
			SetupComplexFormatting();
			complexFormattingEnabled = true;
		}
	}

	private DataTable CreatePrototypeAdoDataTable(bool complexFormatting)
	{
		DataTable dataTable = new DataTable(TargetEntity.Name);
		dataTable.Locale = CultureInfo.InvariantCulture;
		ITypeDescriptorCollection typeDescriptorCollection = ChildTypeDescriptors;
		foreach (ITypeDescriptor item in typeDescriptorCollection)
		{
			Type type = null;
			INamedPropertyDictionary properties = item.GetProperties();
			type = ((!complexFormatting || (!properties.ContainsKey("FormatString") && !properties.ContainsKey("RendererDefinition"))) ? rootTypeDescriptorParameter.TypeReflector.GetDotNetType(item) : typeof(string));
			if (type.IsGenericType && type.GetGenericTypeDefinition() == typeof(Nullable<>))
			{
				type = type.GetGenericArguments()[0];
			}
			DataColumn dataColumn = new DataColumn(item.Name, type);
			if (item.ContainsLocalizedDisplayName())
			{
				dataColumn.Caption = item.GetLocalizedDisplayName();
			}
			else
			{
				dataColumn.Caption = item.GetDefaultDisplayName();
			}
			dataTable.Columns.Add(dataColumn);
		}
		return dataTable;
	}

	private void SetupComplexFormatting()
	{
		typeDescriptors = new Dictionary<string, ITypeDescriptorCollection>(ChildTypeDescriptors.Count);
		renderers = new Dictionary<string, object>(ChildTypeDescriptors.Count);
	}

	internal void GetFormatter(ITypeDescriptor fieldTypeDescriptor, string dottedPath, out object renderer, out ITypeDescriptorCollection fieldSubPartDescriptors)
	{
		if (!complexFormattingEnabled)
		{
			renderer = null;
			fieldSubPartDescriptors = null;
			return;
		}
		if (renderers.TryGetValue(dottedPath, out renderer))
		{
			typeDescriptors.TryGetValue(dottedPath, out fieldSubPartDescriptors);
			return;
		}
		ITypeDescriptorInternal typeDescriptorInternal = fieldTypeDescriptor as ITypeDescriptorInternal;
		fieldSubPartDescriptors = typeDescriptorInternal.GetLeaves();
		typeDescriptors[dottedPath] = fieldSubPartDescriptors;
		INamedPropertyDictionary properties = fieldTypeDescriptor.GetProperties();
		if (properties.ContainsKey("FormatString"))
		{
			if (properties["FormatString"] is string)
			{
				renderer = ((string)properties["FormatString"]).Trim();
				renderers[dottedPath] = renderer;
				return;
			}
			throw new InvalidMetadataPropertyException("FormatString", dottedPath, typeof(ITypeDescriptor), ExceptionHelper.Instance);
		}
		if (properties.ContainsKey("RendererDefinition"))
		{
			if (properties["RendererDefinition"] is string)
			{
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
					renderers[dottedPath] = method;
					renderer = method;
					return;
				}
				catch (Exception inner)
				{
					throw new InvalidMetadataPropertyException(null, inner, "RendererDefinition", dottedPath, typeof(ITypeDescriptor), ExceptionHelper.Instance);
				}
			}
			throw new InvalidMetadataPropertyException("RendererDefinition", dottedPath, typeof(ITypeDescriptor), ExceptionHelper.Instance);
		}
		renderers[dottedPath] = null;
	}
}
