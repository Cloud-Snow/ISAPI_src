using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure.Collections;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure.Collections;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class ExecutionContext : MarshalByRefObject, IExecutionContext, IDisposable, IExecutionContextInternal
{
	[ThreadStatic]
	internal static ExecutionContext Current;

	private IDictionary<string, object> properties;

	private IList<string> manageList;

	private ReadOnlyCollection<IExecutionInfo> executionList;

	private bool preventExecution;

	private IMethodInstance nextMehtodInstance;

	public object this[string propertyName]
	{
		get
		{
			return properties[propertyName];
		}
		set
		{
			properties[propertyName] = value;
		}
	}

	public Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<IExecutionInfo> ExecutedMethods => executionList;

	bool IExecutionContextInternal.PreventNextExecution
	{
		get
		{
			return preventExecution;
		}
		set
		{
			preventExecution = value;
		}
	}

	IMethodInstance IExecutionContextInternal.FollowingMethodInstance
	{
		get
		{
			return nextMehtodInstance;
		}
		set
		{
			nextMehtodInstance = value;
		}
	}

	public event ExecutionEventHandler MethodExecuted;

	public event ExecutionEventHandler MethodExecuting;

	internal ExecutionContext()
	{
		if (Current != null)
		{
			throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_ExecutionContext_ThereCanBeOnlyOne"));
		}
		Current = this;
		properties = new Dictionary<string, object>();
		manageList = new List<string>();
		executionList = new ReadOnlyCollection<IExecutionInfo>();
		preventExecution = false;
	}

	~ExecutionContext()
	{
		Dispose(disposing: false);
	}

	public bool IsPropertyDefined(string propertyName)
	{
		return properties.ContainsKey(propertyName);
	}

	public bool UndefineProperty(string propertyName)
	{
		return properties.Remove(propertyName);
	}

	public bool IsManagedProperty(string propertyName)
	{
		if (!properties.ContainsKey(propertyName))
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_ExecutionContext_PropertyNotDefined"), new object[1] { propertyName }));
		}
		return manageList.Contains(propertyName);
	}

	public void ManageProperty(string propertyName)
	{
		if (!properties.ContainsKey(propertyName))
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_ExecutionContext_PropertyNotDefined"), new object[1] { propertyName }));
		}
		if (!IsManagedProperty(propertyName))
		{
			manageList.Add(propertyName);
		}
	}

	public void UnManageProperty(string propertyName)
	{
		if (!properties.ContainsKey(propertyName))
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_ExecutionContext_PropertyNotDefined"), new object[1] { propertyName }));
		}
		if (IsManagedProperty(propertyName))
		{
			manageList.Remove(propertyName);
		}
	}

	public void Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}

	protected virtual void Dispose(bool disposing)
	{
		if (!disposing)
		{
			return;
		}
		Current = null;
		foreach (string manage in manageList)
		{
			object obj = this[manage];
			if (obj is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		foreach (IExecutionInfo execution in executionList)
		{
			execution.Dispose();
		}
		properties.Clear();
	}

	internal void AddExecutedMethod(IExecutionInfo info)
	{
		executionList.Add(info);
	}

	internal bool RaiseMethodExecuting(IExecutionInfo info)
	{
		if (this.MethodExecuting != null)
		{
			this.MethodExecuting(this, info);
			return true;
		}
		return false;
	}

	internal bool RaiseMethodExecuted(IExecutionInfo info)
	{
		if (this.MethodExecuted != null)
		{
			this.MethodExecuted(this, info);
			return true;
		}
		return false;
	}
}
