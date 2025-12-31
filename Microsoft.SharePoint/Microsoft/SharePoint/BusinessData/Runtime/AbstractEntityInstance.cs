using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Reflection;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[ClientCallableType(ServerTypeId = "C75B5D2D-1E0C-41E2-89D1-A3B6016AC9CE", Name = "EntityInstance", ExpandoFieldsPropertyName = "fieldNames_Client", GetExpandoFieldValueMethodName = "GetFieldValue_Client", FactoryType = typeof(BCSObjectFactory), ObjectIdentityPropertyName = "CanonicalId")]
internal class AbstractEntityInstance : AbstractInstance, IEntityInstance, IInstance, IFieldValueDictionary, IDataRowProvider
{
	private object[] identifierValues;

	private SharedEntityState sharedEntityState;

	private OperationMode instanceOperationMode;

	internal string[] fieldNames_Client => base.InternalFieldValueDictionary.fieldNames_Client;

	internal string CanonicalId => BCSObjectFactory.GetEntityInstanceCanonicalId(this);

	public virtual OperationMode InstanceOperationMode
	{
		get
		{
			VerifyDisposition();
			return instanceOperationMode;
		}
	}

	public virtual bool IsPublished
	{
		get
		{
			VerifyDisposition();
			return true;
		}
	}

	public ILobSystemInstance LobSystemInstance
	{
		get
		{
			VerifyDisposition();
			return sharedEntityState.LobSystemInstance;
		}
	}

	public string RelatedSpecificFinderName
	{
		get
		{
			VerifyDisposition();
			return ViewDefinition.RelatedSpecificFinderName;
		}
	}

	public IEntity Entity
	{
		get
		{
			VerifyDisposition();
			return (IEntity)base.DataClass;
		}
	}

	public virtual DataTable EntityAsDataTable
	{
		get
		{
			VerifyDisposition();
			return GetEntityAsDataTable(format: false);
		}
	}

	public virtual DataTable EntityAsFormattedDataTable
	{
		get
		{
			VerifyDisposition();
			return GetEntityAsDataTable(format: true);
		}
	}

	protected virtual SharedEntityState SharedEntityState
	{
		get
		{
			VerifyDisposition();
			return sharedEntityState;
		}
	}

	public AbstractEntityInstance(IMethodInstance methodInstance, object adapterObject, ILobSystemInstance lobSystemInstance)
		: base(methodInstance, adapterObject)
	{
		if (methodInstance == null)
		{
			throw new ArgumentNullException("methodInstance");
		}
		IEntity entity = ((methodInstance is IAssociation association) ? association.GetDestination() : (methodInstance.GetMethod().GetDataClass() as IEntity));
		sharedEntityState = new SharedEntityState(entity, methodInstance, lobSystemInstance);
		OperationMode defaultOperationMode = entity.GetDefaultOperationMode();
		instanceOperationMode = new OperationMode(CacheUsage.Online, TimeSpan.Zero, allowPartialData: false, defaultOperationMode.DoNotDetectConflicts);
	}

	internal AbstractEntityInstance(SharedEntityState sharedEntityState, object adapterObject)
		: base(sharedEntityState, adapterObject)
	{
		this.sharedEntityState = sharedEntityState;
		OperationMode defaultOperationMode = sharedEntityState.TargetEntity.GetDefaultOperationMode();
		instanceOperationMode = new OperationMode(CacheUsage.Online, TimeSpan.Zero, allowPartialData: false, defaultOperationMode.DoNotDetectConflicts);
	}

	public AbstractEntityInstance(IMethodInstance methodInstance, object[] identifierValues, ILobSystemInstance lobSystemInstance)
		: base(methodInstance, lobSystemInstance)
	{
		if (methodInstance == null)
		{
			throw new ArgumentNullException("methodInstance");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		if (identifierValues == null)
		{
			throw new ArgumentNullException("identifierValues");
		}
		IEntity entity = ((methodInstance is IAssociation association) ? association.GetDestination() : (methodInstance.GetMethod().GetDataClass() as IEntity));
		if (entity == null)
		{
			throw new ArgumentException("methodInstance");
		}
		sharedEntityState = new SharedEntityState(entity, methodInstance, lobSystemInstance);
		object instance = base.AdapterObject;
		ITypeReflector typeReflector = base.TypeDescriptor.GetParameter().TypeReflector;
		foreach (ITypeDescriptor typeDescriptorsWithIdentifier in ((ITypeDescriptorInternal)base.TypeDescriptor).GetTypeDescriptorsWithIdentifiers())
		{
			IIdentifier identifier = typeDescriptorsWithIdentifier.GetIdentifier();
			if (identifier.GetEntity().Id == entity.Id)
			{
				typeReflector.Set(typeDescriptorsWithIdentifier, base.TypeDescriptor, ref instance, identifierValues[identifier.OrdinalNumber]);
			}
		}
		OperationMode defaultOperationMode = entity.GetDefaultOperationMode();
		instanceOperationMode = new OperationMode(CacheUsage.Online, TimeSpan.Zero, allowPartialData: false, defaultOperationMode.DoNotDetectConflicts);
	}

	public object GetFormatted(IField field)
	{
		VerifyDisposition();
		if (field == null)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_AbstractInstance_FieldIsNull"), new object[1] { "field" }));
		}
		if (field.Name == null)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_AbstractInstance_FieldNameIsNull"), new object[1] { "field" }));
		}
		return GetFormatted(field.Name);
	}

	public object GetFormatted(string fieldName)
	{
		VerifyDisposition();
		if (fieldName == null)
		{
			throw new ArgumentNullException("fieldName");
		}
		ITypeDescriptorCollection fieldSubPartDescriptors = null;
		object renderer = null;
		if (SharedEntityState.IsComplexFormattingEnabled)
		{
			ITypeDescriptor typeDescriptor = ViewDefinition.GetTypeDescriptor(fieldName);
			SharedEntityState.GetFormatter(typeDescriptor, fieldName, out renderer, out fieldSubPartDescriptors);
		}
		if (renderer != null && fieldSubPartDescriptors != null && fieldSubPartDescriptors.Count > 1)
		{
			try
			{
				object instance = SharedEntityState.RootTypeDescriptorParameter.TypeReflector.Get(fieldSubPartDescriptors[0], SharedEntityState.RootTypeDescriptor, base.AdapterObject);
				object[] array = new object[fieldSubPartDescriptors.Count - 1];
				for (int i = 1; i < fieldSubPartDescriptors.Count; i++)
				{
					array[i - 1] = SharedEntityState.RootTypeDescriptorParameter.TypeReflector.Get(fieldSubPartDescriptors[i], fieldSubPartDescriptors[0], instance);
					if (array[i - 1] == null)
					{
						array[i - 1] = string.Empty;
					}
				}
				string text = renderer as string;
				MethodInfo methodInfo = renderer as MethodInfo;
				if (text != null)
				{
					return string.Format(CultureInfo.CurrentCulture, text.Trim(), array);
				}
				if (methodInfo != null)
				{
					return methodInfo.Invoke(null, new object[1] { array });
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1920363620u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "Exception during complex format rendering: " + ex.ToString());
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Entity_FieldRenderingError"), new object[2] { fieldName, ex.Message }), ex);
			}
		}
		return base[fieldName];
	}

	internal object GetFieldValue_Client(string fieldDotNotation)
	{
		return base.InternalFieldValueDictionary.GetFieldValue_Client(fieldDotNotation);
	}

	[ClientCallableExceptionConstraint(FixedId = "argumentnull", ErrorType = typeof(ArgumentNullException), Condition = "Field dot notation is null or empty")]
	[ClientCallableExceptionConstraint(FixedId = "invalidoperation", ErrorType = typeof(InvalidOperationException), Condition = "Type descriptor with the given dot notation does not exist")]
	[ClientCallableMethod(Name = "SetFieldValue", SetExpandoFieldValueIndexer = true)]
	internal void SetFieldValue_Client(string fieldDotNotation, object value)
	{
		base.InternalFieldValueDictionary.SetFieldValue_Client(fieldDotNotation, value);
	}

	[ClientCallableExceptionConstraint(FixedId = "argumentnull", ErrorType = typeof(ArgumentNullException), Condition = "Atleast one of the given field dot notations is null or empty")]
	[ClientCallableExceptionConstraint(FixedId = "invalidoperation", ErrorType = typeof(InvalidOperationException), Condition = "Type descriptor with the given dot notation does not exist")]
	[ClientCallableMethod(Name = "CreateInstance")]
	internal void CreateInstance_Client(string fieldInstanceDotNotation, string fieldDotNotation)
	{
		base.InternalFieldValueDictionary.CreateInstance_Client(fieldInstanceDotNotation, fieldDotNotation);
	}

	[ClientCallableExceptionConstraint(FixedId = "argumentnull", ErrorType = typeof(ArgumentNullException), Condition = "Field dot notation is null or empty")]
	[ClientCallableExceptionConstraint(FixedId = "invalidoperation", ErrorType = typeof(InvalidOperationException), Condition = "Type descriptor with the given dot notation does not exist")]
	[ClientCallableMethod(Name = "CreateCollectionInstance")]
	internal void CreateCollectionInstance_Client(string fieldDotNotation, int size)
	{
		base.InternalFieldValueDictionary.CreateCollectionInstance_Client(fieldDotNotation, size);
	}

	[ClientCallable]
	public virtual Identity GetIdentity()
	{
		VerifyDisposition();
		if (identifierValues == null)
		{
			IParameter parameter = SharedEntityState.MethodInstance.GetReturnTypeDescriptor().GetParameter();
			object[] array = new object[parameter.OrdinalNumber + 1];
			array[parameter.OrdinalNumber] = base.AdapterObject;
			IdentifierProvider identifierProvider = new IdentifierProvider(array, parameter, Entity);
			identifierValues = identifierProvider.GetPrimaryIdentifierForMethodInstanceReturnTypeDescriptor(SharedEntityState.MethodInstance).GetIdentity().GetIdentifierValues();
		}
		return new Identity(identifierValues);
	}

	public virtual DataRow EntityAsDataRow(DataTable tableToAddRowTo)
	{
		VerifyDisposition();
		return EntityAsDataRow(tableToAddRowTo, formattedFields: false);
	}

	public virtual DataRow EntityAsFormattedDataRow(DataTable tableToAddRowTo)
	{
		VerifyDisposition();
		return EntityAsDataRow(tableToAddRowTo, formattedFields: true);
	}

	public virtual IEntityInstance SwitchView(string specificFinderName)
	{
		return SwitchView(specificFinderName, readNow: true);
	}

	public virtual IEntityInstance SwitchView(string specificFinderName, bool readNow)
	{
		VerifyDisposition();
		if (readNow)
		{
			return Entity.FindSpecific(GetIdentity(), specificFinderName, LobSystemInstance, InstanceOperationMode);
		}
		return new ReadOnAccessEntityInstance(Entity, GetIdentity(), specificFinderName, LobSystemInstance, InstanceOperationMode);
	}

	public override object Execute(IMethodInstance methodInstanceToExecute)
	{
		VerifyDisposition();
		if (methodInstanceToExecute == null)
		{
			throw new ArgumentNullException("methodInstanceToExecute");
		}
		IMethod method = methodInstanceToExecute.GetMethod();
		IMethodInternal methodInternal = method as IMethodInternal;
		IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
		object[] overrideArgs = methodInternal.CreateDefaultParameterInstancesInternal(methodInstanceToExecute, nonReturnParameters);
		return EntityRuntime.Instance.ExecuteWithInstance(this, methodInstanceToExecute, ref overrideArgs);
	}

	public override object Execute(IMethodInstance methodInstanceToExecute, ref object[] overrideArgs)
	{
		VerifyDisposition();
		return EntityRuntime.Instance.ExecuteWithInstance(this, methodInstanceToExecute, ref overrideArgs);
	}

	public virtual void Associate(Microsoft.BusinessData.Runtime.EntityInstanceCollection instances, IAssociation association)
	{
		VerifyDisposition();
		AssociateInternal(instances, association, throwOnTemporary: true);
	}

	internal void AssociateInternal(Microsoft.BusinessData.Runtime.EntityInstanceCollection instances, IAssociation association, bool throwOnTemporary)
	{
		if (instances == null)
		{
			throw new ArgumentNullException("instances");
		}
		if (association == null)
		{
			throw new ArgumentNullException("association");
		}
		if (throwOnTemporary)
		{
			foreach (IEntityInstance instance in instances)
			{
				if (instance.GetIdentity().IsTemporary)
				{
					ULS.SendTraceTag(2471680u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Online instances cannot be associated to instances with temporary identities.");
					throw new InvalidOperationException(Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_OnlineInstanceAssociationError"));
				}
			}
		}
		IParameter parameter = SharedEntityState.MethodInstance.GetReturnTypeDescriptor().GetParameter();
		object[] array = new object[parameter.OrdinalNumber + 1];
		array[parameter.OrdinalNumber] = base.AdapterObject;
		IdentifierProvider identifierProvider = new IdentifierProvider(array, parameter, Entity);
		IDictionary<IEntity, CompositeIdentifier> foreignCompositeIdentifiersForMethodInstanceReturnTypeDescriptor = identifierProvider.GetForeignCompositeIdentifiersForMethodInstanceReturnTypeDescriptor(((Microsoft.SharePoint.BusinessData.MetadataModel.View)ViewDefinition).MethodInstance, instances, association);
		IDictionary<IEntity, object> dictionary = new Dictionary<IEntity, object>();
		foreach (IEntityInstance instance2 in instances)
		{
			IEntity entity = instance2.Entity;
			if (!foreignCompositeIdentifiersForMethodInstanceReturnTypeDescriptor.ContainsKey(entity))
			{
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs23"), new object[3] { entity.Name, entity.Namespace, association.Name }), "instances");
			}
			if (dictionary.ContainsKey(entity))
			{
				throw new InvalidOperationException(Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Association_DuplicateSourceEntity"));
			}
			dictionary.Add(entity, null);
		}
		if (dictionary.Count != foreignCompositeIdentifiersForMethodInstanceReturnTypeDescriptor.Count)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs12"), new object[3] { association.Name, foreignCompositeIdentifiersForMethodInstanceReturnTypeDescriptor, dictionary.Count }));
		}
		base.InternalFieldValueDictionary.SetDirty();
		foreach (IEntityInstance instance3 in instances)
		{
			CompositeIdentifier compositeIdentifier = foreignCompositeIdentifiersForMethodInstanceReturnTypeDescriptor[instance3.Entity];
			Identity identity = instance3.GetIdentity();
			if (!identity.IsTemporary)
			{
				compositeIdentifier.SetIdentity(identity);
			}
		}
	}

	public void Associate(IEntityInstance instance, IAssociation association)
	{
		VerifyDisposition();
		if (instance == null)
		{
			throw new ArgumentNullException("instance");
		}
		Microsoft.BusinessData.Runtime.EntityInstanceCollection entityInstanceCollection = new Microsoft.BusinessData.Runtime.EntityInstanceCollection(1);
		entityInstanceCollection.Add(instance);
		Associate(entityInstanceCollection, association);
	}

	public virtual void Disassociate(Microsoft.BusinessData.Runtime.EntityInstanceCollection instances, IAssociation association)
	{
		VerifyDisposition();
		if (instances == null)
		{
			throw new ArgumentNullException("instances");
		}
		if (association == null)
		{
			throw new ArgumentNullException("association");
		}
		IParameter parameter = SharedEntityState.MethodInstance.GetReturnTypeDescriptor().GetParameter();
		object[] array = new object[parameter.OrdinalNumber + 1];
		array[parameter.OrdinalNumber] = base.AdapterObject;
		IdentifierProvider identifierProvider = new IdentifierProvider(array, parameter, Entity);
		IDictionary<IEntity, CompositeIdentifier> foreignCompositeIdentifiersForMethodInstanceReturnTypeDescriptor = identifierProvider.GetForeignCompositeIdentifiersForMethodInstanceReturnTypeDescriptor(((Microsoft.SharePoint.BusinessData.MetadataModel.View)ViewDefinition).MethodInstance, instances, association);
		base.InternalFieldValueDictionary.SetDirty();
		foreach (IEntityInstance instance in instances)
		{
			CompositeIdentifier compositeIdentifier = foreignCompositeIdentifiersForMethodInstanceReturnTypeDescriptor[instance.Entity];
			compositeIdentifier.ClearIdentity();
		}
	}

	public void Disassociate(IEntityInstance instance, IAssociation association)
	{
		VerifyDisposition();
		if (instance == null)
		{
			throw new ArgumentNullException("instance");
		}
		Microsoft.BusinessData.Runtime.EntityInstanceCollection entityInstanceCollection = new Microsoft.BusinessData.Runtime.EntityInstanceCollection(1);
		entityInstanceCollection.Add(instance);
		Disassociate(entityInstanceCollection, association);
	}

	public virtual Identity GetAssociatedInstanceIdentity(IAssociation association, IEntity entity)
	{
		VerifyDisposition();
		if (association == null)
		{
			throw new ArgumentNullException("association");
		}
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		return RuntimeHelper.Instance.ExtractIdentity(this, association, entity);
	}

	public IEntityInstanceEnumerator GetAssociatedInstances(IAssociation association, OperationMode mode)
	{
		VerifyDisposition();
		if (association == null)
		{
			throw new ArgumentNullException("association");
		}
		IEntity destination = association.GetDestination();
		Microsoft.BusinessData.Runtime.EntityInstanceCollection entityInstanceCollection = new Microsoft.BusinessData.Runtime.EntityInstanceCollection();
		entityInstanceCollection.Add(this);
		return destination.FindAssociated(entityInstanceCollection, association, sharedEntityState.LobSystemInstance, mode);
	}

	public IEntityInstanceEnumerator GetAssociatedInstances(IAssociation association, IFilterCollection filters, OperationMode mode)
	{
		VerifyDisposition();
		if (association == null)
		{
			throw new ArgumentNullException("association");
		}
		if (filters == null)
		{
			throw new ArgumentNullException("filters");
		}
		IEntity destination = association.GetDestination();
		Microsoft.BusinessData.Runtime.EntityInstanceCollection entityInstanceCollection = new Microsoft.BusinessData.Runtime.EntityInstanceCollection();
		entityInstanceCollection.Add(this);
		return destination.FindAssociated(entityInstanceCollection, association, filters, sharedEntityState.LobSystemInstance, mode);
	}

	public virtual IEntityInstanceEnumerator GetAssociatedInstances(IAssociation association)
	{
		VerifyDisposition();
		return GetAssociatedInstances(association, InstanceOperationMode);
	}

	public virtual IEntityInstanceEnumerator GetAssociatedInstances(IAssociation association, IFilterCollection filters)
	{
		VerifyDisposition();
		return GetAssociatedInstances(association, filters, InstanceOperationMode);
	}

	public byte[] GetSecurityDescriptor()
	{
		VerifyDisposition();
		return EntityRuntime.Instance.GetSecurityDescriptor(Entity, GetIdentity(), LobSystemInstance);
	}

	public virtual void Publish()
	{
		VerifyDisposition();
	}

	[ClientCallableExceptionConstraint(FixedId = "accessdenied", ErrorType = typeof(AccessDeniedException), Condition = "User does not have permission to delete the external item.")]
	[ClientCallableExceptionConstraint(FixedId = "objectnotfound", ErrorType = typeof(ObjectNotFoundException), Condition = "The item to delete does not exist anymore.")]
	[ClientCallableMethod(Name = "DeleteObject")]
	public virtual void Delete()
	{
		DeleteInternal();
	}

	internal void DeleteInternal()
	{
		VerifyDisposition();
		EntityRuntime.Instance.Delete(this);
		disposed = true;
	}

	[ClientCallableExceptionConstraint(FixedId = "accessdenied", ErrorType = typeof(AccessDeniedException), Condition = "User does not have permission to update the external item.")]
	[ClientCallableExceptionConstraint(FixedId = "objectnotfound", ErrorType = typeof(ObjectNotFoundException), Condition = "The item to update does not exist anymore.")]
	[ClientCallableMethod(ReturnThisObjectState = true)]
	public virtual void Update()
	{
		VerifyDisposition();
		HashCode previousHash = base.InternalFieldValueDictionary.PreviousHash;
		HashCode obj = base.InternalFieldValueDictionary.CalculateHashCode();
		if (!previousHash.Equals(obj))
		{
			Update(!InstanceOperationMode.DoNotDetectConflicts);
		}
	}

	internal void ReadlessUpdate(IFieldValueDictionary previousValues)
	{
		VerifyDisposition();
		UpdateReadlessInternal(previousValues);
	}

	internal void UpdateFromPreviousState(IFieldValueDictionary previousValues)
	{
		VerifyDisposition();
		UpdateReadlessInternal(previousValues);
	}

	private void UpdateReadlessInternal(IFieldValueDictionary previousValues)
	{
		IMethodInstance first = EntityRuntime.Instance.FindUpdaterMethodInstances(this, Entity).First;
		IDictionary<string, IField> fieldDictionary = ((Microsoft.SharePoint.BusinessData.MetadataModel.View)ViewDefinition).FieldDictionary;
		IDictionary<string, object> dictionary = new Dictionary<string, object>();
		if (previousValues != null)
		{
			foreach (IField value in fieldDictionary.Values)
			{
				dictionary[value.Name] = previousValues[Microsoft.BusinessData.Infrastructure.Util.EscapeDotNotationPath(value.Name)];
			}
		}
		UpdateInternal(first, this, dictionary);
	}

	private void Update(bool compareHash)
	{
		Pair<IMethodInstance, IMethodInstance> pair = EntityRuntime.Instance.FindUpdaterMethodInstances(this, Entity);
		IMethodInstance first = pair.First;
		IMethodInstance second = pair.Second;
		IEntityInstance instanceToUpdate = this;
		IDictionary<string, IField> fieldDictionary = ((Microsoft.SharePoint.BusinessData.MetadataModel.View)ViewDefinition).FieldDictionary;
		IDictionary<string, object> dictionary = new Dictionary<string, object>();
		if (compareHash)
		{
			IEntityInstance entityInstance = Entity.FindSpecific(GetIdentity(), second.Name, LobSystemInstance, InstanceOperationMode);
			IFieldCollection fields = entityInstance.ViewDefinition.Fields;
			Microsoft.SharePoint.BusinessData.MetadataModel.Collections.TypeDescriptorCollection typeDescriptorCollection = new Microsoft.SharePoint.BusinessData.MetadataModel.Collections.TypeDescriptorCollection(fieldDictionary.Count);
			object[] array = new object[fieldDictionary.Count];
			int num = 0;
			foreach (IField item in fields)
			{
				if (fieldDictionary.ContainsKey(item.Name))
				{
					typeDescriptorCollection.Add(item.TypeDescriptor);
					array[num++] = entityInstance[item];
				}
			}
			HashCode obj = new HashCode(FieldValueHelpers.CalculateHashCode(typeDescriptorCollection, array, ViewDefinition));
			if (!base.InternalFieldValueDictionary.PreviousHash.Equals(obj))
			{
				throw new InvalidOperationException(Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Exception_AbstractEntityInstance_UpdateConflictDetected"));
			}
			IFieldValueDictionaryInternal fieldValueDictionaryInternal = entityInstance as IFieldValueDictionaryInternal;
			IDictionary<string, IField> dictionary2 = new Dictionary<string, IField>();
			foreach (IField field in entityInstance.ViewDefinition.Fields)
			{
				dictionary2.Add(field.Name, field);
			}
			foreach (IField value in fieldDictionary.Values)
			{
				string text = FieldValueHelpers.Escape(value.Name);
				dictionary[text] = fieldValueDictionaryInternal[text];
				if (value.TypeDescriptor.ContainsReadOnly)
				{
					if (!value.TypeDescriptor.IsReadOnly)
					{
						fieldValueDictionaryInternal.SetIgnoringReadOnly(dictionary2[text], this[value]);
					}
				}
				else
				{
					fieldValueDictionaryInternal[text] = this[value];
				}
			}
			instanceToUpdate = entityInstance;
		}
		UpdateInternal(first, instanceToUpdate, dictionary);
		base.InternalFieldValueDictionary.AcceptChangesAsOriginal();
	}

	private void UpdateInternal(IMethodInstance updater, IEntityInstance instanceToUpdate, IDictionary<string, object> preValues)
	{
		IParameterCollection nonReturnParameters = ((IMethodInternal)updater.GetMethod()).GetNonReturnParameters();
		object[] args = ((IMethodInternal)updater.GetMethod()).CreateDefaultParameterInstancesInternal(updater, nonReturnParameters);
		FillInFields(ref args, nonReturnParameters, instanceToUpdate, preValues);
		EntityRuntime.Instance.ExecuteInternal(Entity, LobSystemInstance, LobSystemInstance.GetLobSystem(), updater, updater.GetMethod(), nonReturnParameters, ref args, updater.GetFilters());
	}

	private static void FillInFields(ref object[] args, IParameterCollection parameters, IFieldValueDictionary fieldValues, IDictionary<string, object> preValues)
	{
		IDictionary<string, Pair<ITypeDescriptor, ITypeDescriptor>> dictionary = new Dictionary<string, Pair<ITypeDescriptor, ITypeDescriptor>>();
		IDictionary<string, Pair<ITypeDescriptor, ITypeDescriptor>> dictionary2 = new Dictionary<string, Pair<ITypeDescriptor, ITypeDescriptor>>();
		foreach (IField field in fieldValues.ViewDefinition.Fields)
		{
			if (dictionary.ContainsKey(field.Name))
			{
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs24"), field.Name, ((Microsoft.SharePoint.BusinessData.MetadataModel.View)fieldValues.ViewDefinition).MethodInstance.Name, ((Microsoft.SharePoint.BusinessData.MetadataModel.View)fieldValues.ViewDefinition).MethodInstance.GetMethod().GetDataClass().Name, ((Microsoft.SharePoint.BusinessData.MetadataModel.View)fieldValues.ViewDefinition).MethodInstance.GetMethod().GetDataClass().Namespace), field.TypeDescriptor, "Name", ExceptionHelper.Instance);
			}
			dictionary[field.Name] = default(Pair<ITypeDescriptor, ITypeDescriptor>);
			dictionary2[field.Name] = default(Pair<ITypeDescriptor, ITypeDescriptor>);
		}
		foreach (IParameter parameter in parameters)
		{
			ITypeDescriptorCollection typeDescriptorsRecursive = ((ITypeDescriptorInternal)parameter.GetRootTypeDescriptor()).GetTypeDescriptorsRecursive((ITypeDescriptor candidate) => (candidate.Flags & TypeDescriptorFlags.UpdaterField) == TypeDescriptorFlags.UpdaterField);
			foreach (ITypeDescriptor item in typeDescriptorsRecursive)
			{
				if (!dictionary.ContainsKey(item.Name))
				{
					throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_CreatorUpdaterMismatch"), item.Name, item.GetParameter().GetMethod(), item.GetParameter().GetMethod().GetDataClass()
						.Namespace, item.GetParameter().GetMethod().GetDataClass()
							.Name, "UpdaterField"), item, "UpdaterField", ExceptionHelper.Instance);
						}
						Pair<ITypeDescriptor, ITypeDescriptor> pair = dictionary[item.Name];
						if (pair.First == null && pair.Second == null)
						{
							dictionary[item.Name] = new Pair<ITypeDescriptor, ITypeDescriptor>(parameter.GetRootTypeDescriptor(), item);
							continue;
						}
						throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs25"), item.Name, item.GetParameter().GetMethod(), item.GetParameter().GetMethod().GetDataClass()
							.Namespace, item.GetParameter().GetMethod().GetDataClass()
								.Name, "UpdaterField"), item, "UpdaterField", ExceptionHelper.Instance);
							}
							typeDescriptorsRecursive = ((ITypeDescriptorInternal)parameter.GetRootTypeDescriptor()).GetTypeDescriptorsRecursive((ITypeDescriptor candidate) => (candidate.Flags & TypeDescriptorFlags.PreUpdaterField) == TypeDescriptorFlags.PreUpdaterField);
							foreach (ITypeDescriptor item2 in typeDescriptorsRecursive)
							{
								if (!dictionary.ContainsKey(item2.Name))
								{
									throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_CreatorUpdaterMismatch"), item2.Name, item2.GetParameter().GetMethod(), item2.GetParameter().GetMethod().GetDataClass()
										.Namespace, item2.GetParameter().GetMethod().GetDataClass()
											.Name, "PreUpdaterField"), item2, "PreUpdaterField", ExceptionHelper.Instance);
										}
										_ = dictionary2[item2.Name];
										dictionary2[item2.Name] = new Pair<ITypeDescriptor, ITypeDescriptor>(parameter.GetRootTypeDescriptor(), item2);
									}
								}
								foreach (IField field2 in fieldValues.ViewDefinition.Fields)
								{
									if (dictionary.ContainsKey(field2.Name))
									{
										Pair<ITypeDescriptor, ITypeDescriptor> pair2 = dictionary[field2.Name];
										if (pair2.First != null && pair2.Second != null)
										{
											ITypeDescriptor first = pair2.First;
											ITypeDescriptor second = pair2.Second;
											ITypeReflector typeReflector = second.GetParameter().TypeReflector;
											if (Microsoft.SharePoint.BusinessData.Infrastructure.Util.AreTypesIncompatible(second, fieldValues[field2], typeReflector))
											{
												throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs27"), (fieldValues[field2] != null) ? fieldValues[field2] : "null", (fieldValues[field2] != null) ? fieldValues[field2].GetType().FullName : Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), typeReflector.GetDotNetType(second).FullName, second.Name, second.GetParameter().Name, second.GetParameter().GetMethod().Name, second.GetParameter().GetMethod().GetDataClass()
													.Name, second.GetParameter().GetMethod().GetDataClass()
														.Namespace));
													}
													if (first.Id == second.Id)
													{
														args[first.GetParameter().OrdinalNumber] = RuleInterpretingTypeReflector.SetParameterRootValue(first, fieldValues[field2]);
													}
													else
													{
														typeReflector.Set(second, first, ref args[first.GetParameter().OrdinalNumber], fieldValues[field2]);
													}
												}
												else if (!field2.TypeDescriptor.IsReadOnly)
												{
													throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs26"), field2.Name, parameters[0].GetMethod().Name, parameters[0].GetMethod().GetDataClass().Name, parameters[0].GetMethod().GetDataClass().Namespace, "Updater"));
												}
											}
											if (!dictionary2.ContainsKey(field2.Name))
											{
												continue;
											}
											Pair<ITypeDescriptor, ITypeDescriptor> pair3 = dictionary2[field2.Name];
											if (pair3.First != null && pair3.Second != null)
											{
												ITypeDescriptor first2 = pair3.First;
												ITypeDescriptor second2 = pair3.Second;
												ITypeReflector typeReflector2 = second2.GetParameter().TypeReflector;
												if (Microsoft.SharePoint.BusinessData.Infrastructure.Util.AreTypesIncompatible(second2, preValues[field2.Name], typeReflector2))
												{
													throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs27"), (preValues[field2.Name] != null) ? preValues[field2.Name] : "null", (preValues[field2.Name] != null) ? preValues[field2.Name].GetType().FullName : Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), second2.Name, second2.GetParameter().Name, typeReflector2.GetDotNetType(second2).FullName, second2.Name, second2.GetParameter().Name, second2.GetParameter().GetMethod().Name, second2.GetParameter().GetMethod().GetDataClass()
														.Name, second2.GetParameter().GetMethod().GetDataClass()
															.Namespace));
														}
														if (first2.Id == second2.Id)
														{
															args[first2.GetParameter().OrdinalNumber] = RuleInterpretingTypeReflector.SetParameterRootValue(first2, preValues[field2.Name]);
														}
														else
														{
															typeReflector2.Set(second2, first2, ref args[first2.GetParameter().OrdinalNumber], preValues[field2.Name]);
														}
													}
													else
													{
														if (!field2.TypeDescriptor.ContainsIdentifier)
														{
															continue;
														}
														bool flag = true;
														ITypeDescriptorCollection typeDescriptorsWithIdentifiers = TypeDescriptorRuntime.Instance.GetTypeDescriptorsWithIdentifiers(field2.TypeDescriptor);
														foreach (ITypeDescriptor item3 in typeDescriptorsWithIdentifiers)
														{
															if (!item3.IsAssociationSet && !item3.IsReadOnly)
															{
																flag = false;
																break;
															}
														}
														if (!flag)
														{
															throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs28"), field2.Name, parameters[0].GetMethod().Name, parameters[0].GetMethod().GetDataClass().Name, parameters[0].GetMethod().GetDataClass().Namespace));
														}
													}
												}
											}

											public override IStreamableField GetStreamableField(string streamAccessorName)
											{
												VerifyDisposition();
												if (streamAccessorName == null)
												{
													throw new ArgumentNullException("streamAccessorName");
												}
												IMethodInstance methodInstance = base.DataClass.GetMethodInstance(streamAccessorName, MethodInstanceType.StreamAccessor);
												return new StreamableField(methodInstance, this);
											}

											protected virtual DataRow EntityAsDataRow(DataTable tableToAddRowTo, bool formattedFields)
											{
												VerifyDisposition();
												if (tableToAddRowTo == null)
												{
													throw new ArgumentNullException("tableToAddRowTo");
												}
												DataTable dataTableForm = sharedEntityState.DataTableForm;
												DataColumnCollection columns = tableToAddRowTo.Columns;
												DataColumnCollection columns2 = dataTableForm.Columns;
												if (columns != null && columns2 != null && Math.Abs(columns.Count - columns2.Count) > 1)
												{
													throw new ArgumentException(Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Exception_AbstractEntityInstance_cs10"), "tableToAddRowTo");
												}
												DataRow dataRow = tableToAddRowTo.NewRow();
												foreach (ITypeDescriptor childTypeDescriptor in sharedEntityState.ChildTypeDescriptors)
												{
													object obj = (formattedFields ? GetFormatted(Microsoft.BusinessData.Infrastructure.Util.EscapeDotNotationPath(childTypeDescriptor.Name)) : this[Microsoft.BusinessData.Infrastructure.Util.EscapeDotNotationPath(childTypeDescriptor.Name)]);
													try
													{
														dataRow[childTypeDescriptor.Name] = ((obj != null) ? obj : DBNull.Value);
													}
													catch (Exception innerException)
													{
														if (!columns.Contains(childTypeDescriptor.Name) || !columns2.Contains(childTypeDescriptor.Name) || !columns2[childTypeDescriptor.Name].DataType.Equals(columns[childTypeDescriptor.Name].DataType))
														{
															throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs29"), new object[1] { childTypeDescriptor.Name }), "tableToAddRowTo", innerException);
														}
														throw;
													}
												}
												if (columns != null && columns2 != null && columns.Count - columns2.Count == 1)
												{
													object[] subIdentifiers = GetIdentity().GetIdentifierValues();
													try
													{
														dataRow["BdcIdentity"] = Microsoft.SharePoint.BusinessData.Infrastructure.EntityInstanceIdEncoder.EncodeEntityInstanceId(subIdentifiers);
													}
													catch (Exception innerException2)
													{
														if (!columns.Contains("BdcIdentity"))
														{
															throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Microsoft.BusinessData.Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs29"), new object[1] { "BdcIdentity" }), "tableToAddRowTo", innerException2);
														}
														throw;
													}
												}
												tableToAddRowTo.Rows.Add(dataRow);
												return dataRow;
											}

											private DataTable GetEntityAsDataTable(bool format)
											{
												DataTable dataTableForm = sharedEntityState.DataTableForm;
												DataTable dataTable = dataTableForm.Clone();
												dataTable.Columns.Add(new DataColumn("BdcIdentity", typeof(string)));
												EntityAsDataRow(dataTable, format);
												return dataTable;
											}

											internal void ClearIdentifierValuesCache()
											{
												identifierValues = null;
											}

											[ClientCallableExceptionConstraint(FixedId = "argumentnull", ErrorType = typeof(ArgumentNullException), Condition = "Input xml is null or empty")]
											[ClientCallable]
											public override void FromXml(string xml)
											{
												GetIdentity();
												base.FromXml(xml);
											}
										}
