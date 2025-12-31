using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Provides an abstract class for all upgrade delegates. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPDelegate : StopEventReceiver
{
	private object m_obj;

	private Type m_tpObj;

	private Type m_tpDelegate;

	internal static SPDelegate Current
	{
		get
		{
			return SPThreadContext.Items["CURRENT_UPGRADE_DELEGATE"] as SPDelegate;
		}
		set
		{
			SPThreadContext.Items["CURRENT_UPGRADE_DELEGATE"] = value;
		}
	}

	/// <summary>Gets the delegating object.</summary>
	/// <returns>An object that represents the delegating object.</returns>
	protected internal object Object => m_obj;

	internal Type ObjectType
	{
		get
		{
			if (m_tpObj == null)
			{
				m_tpObj = (SPUtility.GetAttribute(Type, typeof(TargetUpgradableObjectAttribute), bRequired: true) as TargetUpgradableObjectAttribute).TargetUpgradableObjectType;
			}
			return m_tpObj;
		}
	}

	/// <summary>Gets the type of the delegate.</summary>
	/// <returns>A System.Type object that represents the delegate type.</returns>
	protected internal Type Type
	{
		get
		{
			if (m_tpDelegate == null)
			{
				m_tpDelegate = GetType();
			}
			return m_tpDelegate;
		}
	}

	/// <summary>Gets the log for the delegate.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Upgrade.SPLog" /> object that represents the log.</returns>
	public SPLog Log => SPLog.GetInstance(Type);

	/// <summary>Gets the Windows SharePoint Services Upgrade Manager.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Upgrade.SPManager" /> object that represents the Upgrade Manager.</returns>
	protected SPManager Manager => SPManager.Instance;

	protected SPUpgradeSession Session => Manager.Session;

	/// <summary>Gets a Boolean value that indicates whether the delegate is applicable.</summary>
	/// <returns>true if the delegate is applicable; otherwise, false.</returns>
	public virtual bool IsApplicable => true;

	/// <summary>Initializes the delegate based on the specified object.</summary>
	/// <param name="o">An object that represents the delegate to be initialized.</param>
	public virtual void Initialize(object o)
	{
		if (o == null)
		{
			throw new ArgumentNullException();
		}
		if (o.GetType().GetCustomAttributes(typeof(UpgradableAttribute), inherit: true).Length == 0)
		{
			throw new ArgumentException(SPResource.GetString("MissingUpgradableAttribute"));
		}
		if (!o.GetType().Equals(ObjectType) && !o.GetType().IsSubclassOf(ObjectType))
		{
			throw new ArgumentException(SPResource.GetString("ArgumentDelegateTypeException"));
		}
		m_obj = o;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.SPDelegate" /> class.</summary>
	protected SPDelegate()
	{
	}
}
