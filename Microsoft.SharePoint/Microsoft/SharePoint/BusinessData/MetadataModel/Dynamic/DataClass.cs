using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class DataClass : AccessControlledMetadataObject, IDataClass, IAccessControlledMetadataObject, IMetadataObject, IMetadataStruct
{
	private string dataClassNamespace;

	private Version version;

	private LobSystem lobSystem;

	private IMetadataCatalog catalog;

	private NamedMethodDictionary methods;

	private NamedMethodInstanceDictionary methodInstances;

	private NamedActionDictionary actions;

	public virtual string Namespace => dataClassNamespace;

	public Version Version => version;

	public IMetadataCatalog Catalog => catalog;

	internal DataClass(string dataClassNamespace, string name, Version version, IDynamicMetadataProvider provider, IMetadataCatalog catalog, LobSystem lobSystem)
		: base(name, provider)
	{
		if (lobSystem == null)
		{
			throw new ArgumentNullException("lobSystem");
		}
		if (dataClassNamespace == null)
		{
			throw new ArgumentNullException("dataClassNamespace");
		}
		if (catalog == null)
		{
			throw new ArgumentNullException("catalog");
		}
		if (version == null)
		{
			throw new ArgumentNullException("version");
		}
		if (dataClassNamespace.Length == 0)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Admin_BadMetadataObjectName"), new object[1] { "MetadataObject" }), "dataClassNamespace");
		}
		if (dataClassNamespace.Length > 255)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Admin_BadMetadataObjectNameLength"), new object[1] { "MetadataObject" }), "dataClassNamespace");
		}
		this.version = version;
		this.catalog = catalog;
		this.lobSystem = lobSystem;
		this.dataClassNamespace = dataClassNamespace;
	}

	public ILobSystem GetLobSystem()
	{
		return lobSystem;
	}

	internal void SetLobSystem(LobSystem lobSystemInput)
	{
		lobSystem = lobSystemInput;
	}

	public virtual object Execute(IMethodInstance methodInstanceToExecute, ILobSystemInstance lobSystemInstance)
	{
		return DataClassRuntime.Instance.Execute(this, methodInstanceToExecute, lobSystemInstance);
	}

	public virtual object Execute(IMethodInstance methodInstanceToExecute, ILobSystemInstance lobSystemInstance, ref object[] overrideArgs)
	{
		return DataClassRuntime.Instance.Execute(this, methodInstanceToExecute, lobSystemInstance, ref overrideArgs);
	}

	public INamedMethodDictionary GetMethods()
	{
		if (methods == null)
		{
			if (base.DynamicMetadataProvider != null)
			{
				methods = base.DynamicMetadataProvider.GetMethods(this);
			}
			else
			{
				methods = new NamedMethodDictionary();
			}
		}
		return methods;
	}

	public INamedMethodInstanceDictionary GetMethodInstances()
	{
		if (methodInstances == null)
		{
			NamedMethodInstanceDictionary namedMethodInstanceDictionary = new NamedMethodInstanceDictionary();
			foreach (IMethod value in GetMethods().Values)
			{
				INamedMethodInstanceDictionary namedMethodInstanceDictionary2 = value.GetMethodInstances();
				foreach (IMethodInstance value2 in namedMethodInstanceDictionary2.Values)
				{
					namedMethodInstanceDictionary.Set(value2.Name, value2);
				}
			}
			methodInstances = namedMethodInstanceDictionary;
		}
		return methodInstances;
	}

	public IMethodInstance GetMethodInstance(string methodInstanceName, MethodInstanceType methodInstanceType)
	{
		if (methodInstanceName == null)
		{
			throw new ArgumentNullException("methodInstanceName");
		}
		INamedMethodInstanceDictionary namedMethodInstanceDictionary = GetMethodInstances();
		foreach (IMethodInstance value in namedMethodInstanceDictionary.Values)
		{
			if (value.MethodInstanceType == methodInstanceType && value.Name.Equals(methodInstanceName))
			{
				return value;
			}
		}
		throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_DataClass_StereotypeNotFoundByName"), methodInstanceName, base.Name, Namespace, methodInstanceType.ToString()), typeof(IMethodInstance), string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_MetadataObjectSearchCriterion_ByName"), new object[1] { methodInstanceName }), ExceptionHelper.Instance);
	}

	public INamedMethodInstanceDictionary GetMethodInstances(MethodInstanceType methodInstanceType)
	{
		INamedMethodInstanceDictionary namedMethodInstanceDictionary = GetMethodInstances();
		NamedMethodInstanceDictionary namedMethodInstanceDictionary2 = new NamedMethodInstanceDictionary();
		foreach (IMethodInstance value in namedMethodInstanceDictionary.Values)
		{
			if (value.MethodInstanceType == methodInstanceType)
			{
				namedMethodInstanceDictionary2.Set(value.Name, value);
			}
		}
		return namedMethodInstanceDictionary2;
	}

	public INamedActionDictionary GetActions()
	{
		if (actions == null)
		{
			if (base.DynamicMetadataProvider != null)
			{
				actions = base.DynamicMetadataProvider.GetActions(this);
			}
			else
			{
				actions = new NamedActionDictionary(3);
			}
		}
		return actions;
	}

	public bool ContainsDefaultAction()
	{
		INamedPropertyDictionary namedPropertyDictionary = GetProperties();
		if (namedPropertyDictionary.ContainsKey("DefaultAction"))
		{
			return namedPropertyDictionary["DefaultAction"] != null;
		}
		return false;
	}

	public IAction GetDefaultAction()
	{
		INamedPropertyDictionary namedPropertyDictionary = GetProperties();
		if (!namedPropertyDictionary.ContainsKey("DefaultAction"))
		{
			throw new MissingMetadataPropertyException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs1"));
		}
		string text;
		try
		{
			text = Convert.ToString(namedPropertyDictionary["DefaultAction"], CultureInfo.InvariantCulture);
		}
		catch (InvalidCastException inner)
		{
			throw new InvalidMetadataPropertyException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs2"), inner);
		}
		if (!string.IsNullOrEmpty(text))
		{
			text = text.Trim();
		}
		foreach (Action value in GetActions().Values)
		{
			if (value.Name == text)
			{
				return value;
			}
		}
		throw new MetadataObjectNotFoundException(typeof(Action), "GetDefaultAction", ExceptionHelper.Instance);
	}

	internal void AddAction(Action action)
	{
		NamedActionDictionary namedActionDictionary = GetActions() as NamedActionDictionary;
		if (namedActionDictionary == null)
		{
			if (actions != null)
			{
				namedActionDictionary = new NamedActionDictionary(actions.Count);
				foreach (KeyValuePair<string, IAction> action2 in actions)
				{
					namedActionDictionary.Set(action2.Key, action2.Value);
				}
			}
			else
			{
				namedActionDictionary = new NamedActionDictionary();
			}
			actions = namedActionDictionary;
		}
		if (!namedActionDictionary.ContainsKey(action.Name))
		{
			namedActionDictionary.Set(action.Name, action);
			return;
		}
		throw new DuplicateMetadataObjectException(namedActionDictionary[action.Name], "Name", ExceptionHelper.Instance);
	}

	protected virtual void AddMethod(Method method)
	{
		NamedMethodDictionary namedMethodDictionary = GetMethods() as NamedMethodDictionary;
		if (namedMethodDictionary == null)
		{
			if (methods != null)
			{
				namedMethodDictionary = new NamedMethodDictionary(methods.Count);
				foreach (KeyValuePair<string, IMethod> method2 in methods)
				{
					namedMethodDictionary.Set(method2.Key, method2.Value);
				}
			}
			else
			{
				namedMethodDictionary = new NamedMethodDictionary();
			}
			methods = namedMethodDictionary;
		}
		if (!namedMethodDictionary.ContainsKey(method.Name))
		{
			namedMethodDictionary.Set(method.Name, method);
			return;
		}
		throw new DuplicateMetadataObjectException(method, "Name", ExceptionHelper.Instance);
	}
}
