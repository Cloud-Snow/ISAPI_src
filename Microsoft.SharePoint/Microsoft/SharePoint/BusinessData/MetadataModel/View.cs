using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.ClientOM;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel;

[ClientCallableType(ServerTypeId = "971264EB-8186-4B1D-9FB0-F3F9D2BDFB66", Name = "EntityView")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class View : MarshalByRefObject, IView
{
	private Microsoft.SharePoint.BusinessData.MetadataModel.Collections.FieldCollection fields;

	private IList<ITypeDescriptor> rootTypeDescriptors;

	private IDictionary<string, IField> fieldDictionary;

	private IMethodInstance methodInstance;

	private IEntity entity;

	private bool isOfParameters;

	private bool shouldIgnoreReadOnly;

	private IDictionary<string, IList<FieldValueHelpers.DotNotationAction>> cacheStructure;

	[ClientCallable]
	public string Name => methodInstance.Name;

	public IFieldCollection Fields
	{
		get
		{
			if (fields == null)
			{
				Microsoft.SharePoint.BusinessData.MetadataModel.Collections.FieldCollection fieldCollection = new Microsoft.SharePoint.BusinessData.MetadataModel.Collections.FieldCollection(5);
				ITypeDescriptor typeDescriptor = rootTypeDescriptors[0];
				ITypeDescriptorCollection childTypeDescriptors = typeDescriptor.GetChildTypeDescriptors();
				if (childTypeDescriptors.Count != 0)
				{
					foreach (ITypeDescriptor item in childTypeDescriptors)
					{
						IField t = new Field(item);
						fieldCollection.Add(t);
					}
				}
				else
				{
					IField t2 = new Field(typeDescriptor);
					fieldCollection.Add(t2);
				}
				fields = fieldCollection;
			}
			return fields;
		}
	}

	[ClientCallableProperty(Name = "Fields")]
	internal Microsoft.SharePoint.BusinessData.MetadataModel.Collections.FieldCollection fields_Client => Fields as Microsoft.SharePoint.BusinessData.MetadataModel.Collections.FieldCollection;

	internal IDictionary<string, IList<FieldValueHelpers.DotNotationAction>> CacheStructureToUse
	{
		get
		{
			if (cacheStructure == null)
			{
				cacheStructure = new Dictionary<string, IList<FieldValueHelpers.DotNotationAction>>();
			}
			return cacheStructure;
		}
		set
		{
			cacheStructure = value;
		}
	}

	[ClientCallable]
	public string RelatedSpecificFinderName
	{
		get
		{
			if (methodInstance.MethodInstanceType == MethodInstanceType.SpecificFinder)
			{
				return methodInstance.Name;
			}
			EnsureEntity();
			INamedMethodInstanceDictionary methodInstances = entity.GetMethodInstances(MethodInstanceType.SpecificFinder);
			SortedDictionary<int, string> sortedDictionary = new SortedDictionary<int, string>();
			foreach (IMethodInstance value in methodInstances.Values)
			{
				IView specificFinderView = entity.GetSpecificFinderView(value.Name);
				Microsoft.SharePoint.BusinessData.MetadataModel.Collections.FieldCollection fieldCollection = null;
				try
				{
					fieldCollection = ((Microsoft.SharePoint.BusinessData.MetadataModel.Collections.FieldCollection)Fields).SubsetComplement((Microsoft.SharePoint.BusinessData.MetadataModel.Collections.FieldCollection)specificFinderView.Fields, (ITypeDescriptor td) => true);
				}
				catch (InvalidOperationException inner)
				{
					ULS.SendTraceTag(2471648u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "The Specific Finder view contains duplicate fields.");
					throw new InvalidProgramException(Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_DuplicateFieldInSpecificFinder"), inner);
				}
				if (fieldCollection != null)
				{
					if (sortedDictionary.ContainsKey(fieldCollection.Count * -1))
					{
						throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_View_AmbiguousSpecificFinders"), new object[3] { MethodInstance.Name, Entity.Name, Entity.Namespace }));
					}
					sortedDictionary[fieldCollection.Count * -1] = value.Name;
				}
			}
			using (SortedDictionary<int, string>.Enumerator enumerator2 = sortedDictionary.GetEnumerator())
			{
				if (enumerator2.MoveNext())
				{
					return enumerator2.Current.Value;
				}
			}
			return null;
		}
	}

	public IEntity Entity
	{
		get
		{
			EnsureEntity();
			return entity;
		}
	}

	internal IMethodInstance MethodInstance => methodInstance;

	internal IEnumerable<ITypeDescriptor> RootTypeDescriptors => rootTypeDescriptors;

	internal bool IsOfParameters => isOfParameters;

	internal IDictionary<string, IField> FieldDictionary
	{
		get
		{
			if (fieldDictionary == null)
			{
				fieldDictionary = new Dictionary<string, IField>(Fields.Count);
				foreach (IField field in Fields)
				{
					fieldDictionary[field.Name] = field;
				}
			}
			return fieldDictionary;
		}
	}

	internal string RootName
	{
		get
		{
			if (isOfParameters)
			{
				return Name;
			}
			return rootTypeDescriptors[0].Name;
		}
	}

	public View(IMethodInstance methodInstance)
		: this(methodInstance, ignoreReadOnly: false)
	{
	}

	internal View(IMethodInstance methodInstance, bool ignoreReadOnly)
	{
		if (methodInstance == null)
		{
			throw new ArgumentNullException("methodInstance");
		}
		switch (methodInstance.MethodInstanceType)
		{
		case MethodInstanceType.Scalar:
		case MethodInstanceType.Deleter:
		case MethodInstanceType.Associator:
		case MethodInstanceType.Disassociator:
		case MethodInstanceType.BinarySecurityDescriptorAccessor:
		case MethodInstanceType.BulkAssociatedIdEnumerator:
		case MethodInstanceType.EventSubscriber:
		case MethodInstanceType.EventUnsubscriber:
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Entity_StereotypeHasNoView"), new object[1] { methodInstance.MethodInstanceType }));
		case MethodInstanceType.Finder:
		case MethodInstanceType.SpecificFinder:
		case MethodInstanceType.GenericInvoker:
		case MethodInstanceType.IdEnumerator:
		case MethodInstanceType.AccessChecker:
		case MethodInstanceType.ChangedIdEnumerator:
		case MethodInstanceType.DeletedIdEnumerator:
		case MethodInstanceType.AssociationNavigator:
		case MethodInstanceType.BulkSpecificFinder:
		case MethodInstanceType.BulkAssociationNavigator:
		case MethodInstanceType.BulkIdEnumerator:
			InitializeView(methodInstance.GetReturnTypeDescriptor());
			break;
		case MethodInstanceType.Creator:
			InitializeView(methodInstance.GetMethod().GetParameters(), TypeDescriptorFlags.CreatorField);
			break;
		case MethodInstanceType.Updater:
			InitializeView(methodInstance.GetMethod().GetParameters(), TypeDescriptorFlags.UpdaterField);
			break;
		default:
			throw new InvalidProgramException();
		}
		this.methodInstance = methodInstance;
		shouldIgnoreReadOnly = ignoreReadOnly;
	}

	private void InitializeView(ITypeDescriptor rootTypeDescriptor)
	{
		if (rootTypeDescriptor == null)
		{
			throw new ArgumentNullException("rootTypeDescriptor");
		}
		isOfParameters = false;
		if (rootTypeDescriptor.IsCollection)
		{
			ITypeDescriptorCollection childTypeDescriptors = rootTypeDescriptor.GetChildTypeDescriptors();
			if (childTypeDescriptors.Count != 1)
			{
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_View_cs0"), new object[1] { rootTypeDescriptor.Id }), rootTypeDescriptor, "IsCollection", ExceptionHelper.Instance);
			}
			rootTypeDescriptors = new List<ITypeDescriptor>(1);
			rootTypeDescriptors.Add(childTypeDescriptors[0]);
		}
		else
		{
			rootTypeDescriptors = new List<ITypeDescriptor>(1);
			rootTypeDescriptors.Add(rootTypeDescriptor);
		}
		fields = null;
	}

	private void InitializeView(IParameterCollection parameters, TypeDescriptorFlags checkFlags)
	{
		isOfParameters = true;
		IDictionary<long, ITypeDescriptor> dictionary = new Dictionary<long, ITypeDescriptor>(parameters.Count);
		IMethod method = null;
		fields = new Microsoft.SharePoint.BusinessData.MetadataModel.Collections.FieldCollection(parameters.Count);
		Queue<ITypeDescriptor> queue = new Queue<ITypeDescriptor>();
		foreach (IParameter parameter in parameters)
		{
			if (parameter.Direction == DirectionType.Return || parameter.Direction == DirectionType.Out)
			{
				continue;
			}
			if (method == null)
			{
				method = parameter.GetMethod();
			}
			else if (method.Id != parameter.GetMethod().Id)
			{
				throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_View_BadRoots"), parameter.Name, parameter.GetMethod().Name, method.Name, "parameters"));
			}
			ITypeDescriptor rootTypeDescriptor = parameter.GetRootTypeDescriptor();
			queue.Enqueue(rootTypeDescriptor);
			while (queue.Count > 0)
			{
				rootTypeDescriptor = queue.Dequeue();
				if ((rootTypeDescriptor.Flags & checkFlags) != TypeDescriptorFlags.None)
				{
					dictionary[rootTypeDescriptor.Id] = rootTypeDescriptor;
					fields.Add(new Field(rootTypeDescriptor));
					continue;
				}
				foreach (ITypeDescriptor childTypeDescriptor in rootTypeDescriptor.GetChildTypeDescriptors())
				{
					queue.Enqueue(childTypeDescriptor);
				}
			}
		}
		rootTypeDescriptors = new List<ITypeDescriptor>(dictionary.Values);
	}

	public IFieldValueDictionary GetDefaultValues()
	{
		return new FieldValueDictionary(this, shouldIgnoreReadOnly);
	}

	[ClientCallableMethod(Name = "GetDefaultValues")]
	internal FieldValueDictionary GetDefaultValues_Client()
	{
		return GetDefaultValues() as FieldValueDictionary;
	}

	public string GetXmlSchema()
	{
		return FieldValueHelpers.GenerateSchema(this);
	}

	[ClientCallableMethod(Name = "GetXmlSchema")]
	internal string GetXmlSchema_Client()
	{
		return GetXmlSchema();
	}

	public ITypeDescriptor GetTypeDescriptor(string fieldDotNotation)
	{
		if (fieldDotNotation == null)
		{
			throw new ArgumentNullException("fieldDotNotation");
		}
		return FieldValueHelpers.GetTypeDescriptorByDotNotation(this, fieldDotNotation, cacheStructure);
	}

	[ClientCallableExceptionConstraint(FixedId = "argumentnull", ErrorType = typeof(ArgumentNullException), Condition = "Field dot notation is null")]
	[ClientCallableExceptionConstraint(FixedId = "invalidoperation", ErrorType = typeof(InvalidOperationException), Condition = "TypeDescriptor with the given dot notation doesn't exist.")]
	[ClientCallableMethod(Name = "GetTypeDescriptor")]
	internal Microsoft.SharePoint.BusinessData.MetadataModel.ClientOM.TypeDescriptor GetTypeDescriptor_Client(string fieldDotNotation)
	{
		return new Microsoft.SharePoint.BusinessData.MetadataModel.ClientOM.TypeDescriptor(GetTypeDescriptor(fieldDotNotation));
	}

	public Type GetType(string fieldDotNotation)
	{
		if (fieldDotNotation == null)
		{
			throw new ArgumentNullException("fieldDotNotation");
		}
		return FieldValueHelpers.GetTypeByDotNotation(this, fieldDotNotation, cacheStructure);
	}

	[ClientCallableExceptionConstraint(FixedId = "argumentnull", ErrorType = typeof(ArgumentNullException), Condition = "Field dot notation is null")]
	[ClientCallableExceptionConstraint(FixedId = "invalidoperation", ErrorType = typeof(InvalidOperationException), Condition = "Type descriptor with the given dot notation doesn't exist.")]
	[ClientCallableMethod(Name = "GetType")]
	internal string GetType_Client(string fieldDotNotation)
	{
		Type type = GetType(fieldDotNotation);
		return type.ToString();
	}

	public bool Verify(string fieldDotNotation)
	{
		if (fieldDotNotation == null)
		{
			throw new ArgumentNullException("fieldDotNotation");
		}
		return FieldValueHelpers.VerifyDotNotation(this, fieldDotNotation, cacheStructure);
	}

	private void EnsureEntity()
	{
		if (entity == null)
		{
			if (!(MethodInstance is IAssociation association))
			{
				entity = MethodInstance.GetMethod().GetDataClass() as IEntity;
			}
			else
			{
				entity = association.GetDestination();
			}
		}
	}
}
