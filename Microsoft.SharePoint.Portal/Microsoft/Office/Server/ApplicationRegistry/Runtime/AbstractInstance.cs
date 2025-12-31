using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.Infrastructure;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.Office.Server.ApplicationRegistry.SystemSpecific.Db;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Represents the base class for all instances in the Business Data Catalog. This is an abstract class and cannot be instantiated.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class AbstractInstance : IInstance
{
	private DataClass dataClass;

	private TypeDescriptor rootTypeDescriptor;

	private object adapterObject;

	private Type adapterObjectType;

	private IDictionary<string, MemberInfo> memberInfoDictionary;

	/// <summary>When overridden in a derived class, gets the DataClass object this instance belongs to.</summary>
	/// <returns>A DataClass object that this instance belongs to.</returns>
	public DataClass DataClass => dataClass;

	/// <summary>When overridden in a derived class, gets the root TypeDescriptor object of this instance.</summary>
	/// <returns>A TypeDescriptor object representing the root type descriptor of the instance.</returns>
	public TypeDescriptor TypeDescriptor => rootTypeDescriptor;

	/// <summary>When overridden in a derived class, gets the native adapter object for this instance. </summary>
	/// <returns>The native adapter object.</returns>
	public object AdapterObject => adapterObject;

	/// <summary>When overridden in a derived class, gets the value of the specified field on the native adapter object wrapped by this IEntityInstance .</summary>
	/// <returns>An object representing the value of the specified field.</returns>
	/// <param name="field">A Field object in the entity instance.</param>
	public virtual object this[Field field]
	{
		get
		{
			if (field == null)
			{
				throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_AbstractInstance_FieldIsNull), new object[1] { "field" }));
			}
			if (field.Name == null)
			{
				throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_AbstractInstance_FieldNameIsNull), new object[1] { "field" }));
			}
			return this[field.Name];
		}
	}

	/// <summary>When overridden in a derived class, gets the value of the field specified by the name on the native adapter object wrapped by this IEntityInstance object.</summary>
	/// <returns>An object representing the value of the specified field.</returns>
	/// <param name="fieldName">The name of a Field object in the entity instance.</param>
	public virtual object this[string fieldName]
	{
		get
		{
			if (fieldName == null)
			{
				throw new ArgumentNullException("fieldName");
			}
			DbAdapterObject dbAdapterObject = adapterObject as DbAdapterObject;
			DataRow dataRow = adapterObject as DataRow;
			if (dbAdapterObject != null)
			{
				try
				{
					object obj = dbAdapterObject[fieldName];
					if (obj == DBNull.Value)
					{
						return null;
					}
					return dbAdapterObject[fieldName];
				}
				catch (ArgumentException innerException)
				{
					throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_AbstractInstance_cs3), new object[1] { fieldName }), "fieldName", innerException);
				}
			}
			if (dataRow != null)
			{
				try
				{
					object obj2 = dataRow[fieldName];
					if (obj2 == DBNull.Value)
					{
						return null;
					}
					return dataRow[fieldName];
				}
				catch (ArgumentException innerException2)
				{
					throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_AbstractInstance_cs3), new object[1] { fieldName }), "fieldName", innerException2);
				}
			}
			if (adapterObject != null)
			{
				MemberInfo memberInfo = null;
				memberInfo = ((memberInfoDictionary == null || !memberInfoDictionary.ContainsKey(fieldName)) ? Util.ProbeType(adapterObjectType, fieldName, BindingFlags.Instance | BindingFlags.Public) : memberInfoDictionary[fieldName]);
				if (memberInfo != null)
				{
					FieldInfo fieldInfo = memberInfo as FieldInfo;
					if (fieldInfo != null)
					{
						return fieldInfo.GetValue(adapterObject);
					}
					PropertyInfo propertyInfo = memberInfo as PropertyInfo;
					if (propertyInfo != null)
					{
						return propertyInfo.GetValue(adapterObject, null);
					}
					throw new InvalidProgramException();
				}
				throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_AbstractInstance_cs5), new object[1] { fieldName }), "fieldName");
			}
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_AbstractInstance_cs6));
		}
	}

	/// <summary>When overridden in a derived class, gets the current view of the instance.</summary>
	/// <returns>A View object representing the current view of the instance.</returns>
	public virtual Microsoft.Office.Server.ApplicationRegistry.MetadataModel.View ViewDefinition => new Microsoft.Office.Server.ApplicationRegistry.MetadataModel.View(TypeDescriptor);

	/// <param name="methodInstance">The MethodInstance object to execute on the instance.</param>
	/// <param name="lobSystemInstance">The LobSystemInstance object that this data class belongs to.</param>
	public AbstractInstance(MethodInstance methodInstance, LobSystemInstance lobSystemInstance)
	{
		if (methodInstance == null)
		{
			throw new ArgumentNullException("methodInstance");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		TypeDescriptor returnTypeDescriptor = methodInstance.GetReturnTypeDescriptor();
		TypeDescriptor typeDescriptor = returnTypeDescriptor;
		if (returnTypeDescriptor.IsCollection)
		{
			typeDescriptor = returnTypeDescriptor.GetChildTypeDescriptors()[0];
		}
		object obj = typeDescriptor.GetParameter().TypeReflector.Instantiate(typeDescriptor, methodInstance);
		if (!(methodInstance is Association association))
		{
			Initialize(methodInstance.GetMethod().GetDataClass(), typeDescriptor, obj);
		}
		else
		{
			Initialize(association.GetDestination(), typeDescriptor, obj);
		}
	}

	/// <summary>Creates a new instance based on the data fields corresponding to the return TypeDescriptor object of the method instance.</summary>
	/// <param name="dataClass">The DataClass object this is an instance of.</param>
	/// <param name="rootTypeDescriptor">The root TypeDescriptor of the method instance that returns the instance.</param>
	/// <param name="adapterObject">The raw adapter object from the back-end application.</param>
	/// <param name="lobSystemInstance">The LobSystemInstance that this instance belongs to.</param>
	public AbstractInstance(DataClass dataClass, TypeDescriptor rootTypeDescriptor, object adapterObject, LobSystemInstance lobSystemInstance)
	{
		if (dataClass == null)
		{
			throw new ArgumentNullException("dataClass");
		}
		if (rootTypeDescriptor == null)
		{
			throw new ArgumentNullException("rootTypeDescriptor");
		}
		if (adapterObject == null)
		{
			throw new ArgumentNullException("adapterObject", string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_AbstractInstance_CannotCreateFromNullAdapterObject)));
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		Parameter parameter = rootTypeDescriptor.GetParameter();
		DataClass dataClass2 = parameter.GetMethod().GetDataClass();
		if (dataClass2.Id != dataClass.Id)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_AbstractInstance_cs0), "rootTypeDescriptor");
		}
		if (!(adapterObject is DbAdapterObject) && !parameter.TypeReflector.GetDotNetType(rootTypeDescriptor).Equals(adapterObject.GetType()))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_AbstractInstance_cs1), "adapterObject");
		}
		if (lobSystemInstance.GetLobSystem().Id != dataClass2.GetLobSystem().Id)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_AbstractInstance_cs2), "rootTypeDescriptor");
		}
		Initialize(dataClass, rootTypeDescriptor, adapterObject);
	}

	internal AbstractInstance(DataClass dataClass, TypeDescriptor rootTypeDescriptor, object adapterObject)
	{
		Initialize(dataClass, rootTypeDescriptor, adapterObject);
	}

	internal AbstractInstance(SharedEntityState sharedEntityState, object adapterObject)
	{
		this.adapterObject = adapterObject;
		if (!sharedEntityState.IsSampleObjectSet && CanUseAdapterObjectSampling())
		{
			sharedEntityState.SetSampleAdapterObject(adapterObject);
		}
		if (CanUseAdapterObjectSampling() && sharedEntityState.MemberInfoDictionary != null)
		{
			memberInfoDictionary = sharedEntityState.MemberInfoDictionary;
		}
		Initialize(sharedEntityState.TargetEntity, sharedEntityState.RootTypeDescriptor, adapterObject);
	}

	internal void Initialize(DataClass dataClass, TypeDescriptor rootTypeDescriptor, object adapterObject)
	{
		this.dataClass = dataClass;
		this.rootTypeDescriptor = rootTypeDescriptor;
		this.adapterObject = adapterObject;
		adapterObjectType = adapterObject.GetType();
	}

	/// <summary>Executes a specified method instance on the instance.</summary>
	/// <returns>An object that represents the instances returned by the back-end method that is invoked.</returns>
	/// <param name="methodToExecute">The MethodInstance object to execute on the instance.</param>
	/// <param name="lobSystemInstance">The LobSystemInstance object that this data class belongs to.</param>
	public abstract object Execute(MethodInstance methodToExecute, LobSystemInstance lobSystemInstance);

	/// <summary>Overrides all or some of the arguments in the back-end method and executes it in the back-end application.</summary>
	/// <returns>An object that represents the instances returned by the back-end method that is invoked.</returns>
	/// <param name="methodToExecute">The MethodInstance object to execute on the instance.</param>
	/// <param name="lobSystemInstance">The LobSystemInstance object that this data class belongs to.</param>
	/// <param name="overrideArgs">An array of objects containing the arguments that should be overridden before executing the method.</param>
	public abstract object Execute(MethodInstance methodToExecute, LobSystemInstance lobSystemInstance, ref object[] overrideArgs);

	/// <summary>When overridden in a derived class, determines whether the instance can use adapter object sampling.</summary>
	/// <returns>true if the instance can use the adapter object sampling; otherwise, false.</returns>
	protected virtual bool CanUseAdapterObjectSampling()
	{
		return false;
	}
}
