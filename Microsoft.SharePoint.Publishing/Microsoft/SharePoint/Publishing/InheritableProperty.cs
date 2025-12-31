using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Base class for inheritable properties on the <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> class.</summary>
/// <typeparam name="TValueType">Base type of the inheritable property. Examples include values such as <paramref name="string" /> and <paramref name="int" />.</typeparam>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class InheritableProperty<TValueType>
{
	private PublishingWeb area;

	/// <summary>Gets the value of the property.</summary>
	public TValueType Value => GetDirectValue(area.Web);

	/// <summary>Indicates whether this property is inheriting its value from the parent <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object.</summary>
	public bool IsInheriting => area.GetBooleanProperty(InheritFlagPropertyName, defaultValue: false);

	/// <summary>Gets the name of the property flag to inherit.</summary>
	/// <returns>A string that specifies the name of the property flag to inherit.</returns>
	protected abstract string InheritFlagPropertyName { get; }

	/// <summary>Sets the value of this property.</summary>
	/// <returns>A LongRunningOperationJob object.</returns>
	/// <param name="value">The property value set by this method.</param>
	public LongRunningOperationJob SetValue(TValueType value)
	{
		return SetValue(value, forceAllSubWebInherit: false);
	}

	/// <summary>Set value of this property.</summary>
	/// <returns>A LongRunningOperationJob object.</returns>
	/// <param name="value">The property value set by this method. </param>
	/// <param name="forceAllSubWebInherit">Forces all subsites to inherit this value, even if the property on a subsite currently does not inherit.</param>
	public LongRunningOperationJob SetValue(TValueType value, bool forceAllSubWebInherit)
	{
		return SetValue(value, forceAllSubWebInherit, null, null);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="value"></param>
	/// <param name="forceAllSubWebInherit"></param>
	/// <param name="successUrl"></param>
	/// <param name="failureUrl"></param>
	public LongRunningOperationJob SetValue(TValueType value, bool forceAllSubWebInherit, string successUrl, string failureUrl)
	{
		SetDirectValue(value, area.Web);
		area.SetBooleanProperty(InheritFlagPropertyName, newValue: false);
		area.NeedWebUpdate = true;
		area.Update();
		return PushPropertyDown(forceAllSubWebInherit, successUrl, failureUrl);
	}

	/// <summary>Sets the flag to indicate whether this property inherits its value from its parent site.</summary>
	/// <returns>A flag indicating whether this property inherits its value from its parent site.</returns>
	/// <param name="inherit">true to inherit; otherwise, false.</param>
	/// <param name="forceAllSubWebInherit">Forces all subsites to inherit this value, even if the property on a subsite currently does not inherit.</param>
	public LongRunningOperationJob SetInherit(bool inherit, bool forceAllSubWebInherit)
	{
		return SetInherit(inherit, forceAllSubWebInherit, null, null);
	}

	/// <summary>Sets the flag to indicate whether this property inherits its value from its parent site.</summary>
	/// <param name="inherit">true to inherit; otherwise, false.
	/// </param>
	/// <param name="forceAllSubWebInherit">Forces all subsites to inherit this value, even if the property on a subsite currently does not inherit.
	/// </param>
	/// <param name="successUrl">A string that specifies the Url indicating success.
	/// </param>
	/// <param name="failureUrl">A string that specifies the Url indicating failure.
	/// </param>
	public LongRunningOperationJob SetInherit(bool inherit, bool forceAllSubWebInherit, string successUrl, string failureUrl)
	{
		if (IsInheriting != inherit)
		{
			if (inherit)
			{
				if (area.IsRoot)
				{
					throw new InvalidOperationException(Resources.GetString("ErrorRootCannotInherit"));
				}
				PublishingWeb parentPublishingWeb = area.ParentPublishingWeb;
				try
				{
					SetDirectValue(GetDirectValue(parentPublishingWeb.Web), area.Web);
				}
				finally
				{
					area.CloseParentWebIfNotFromParentPool();
				}
			}
			area.SetBooleanProperty(InheritFlagPropertyName, inherit);
			area.NeedWebUpdate = true;
			area.Update();
		}
		return PushPropertyDown(forceAllSubWebInherit, successUrl, failureUrl);
	}

	internal LongRunningOperationJob SetInherit(bool inherit, bool forceAllSubWebInherit, ref bool updateRequired)
	{
		return SetInherit(inherit, forceAllSubWebInherit, null, null, ref updateRequired);
	}

	internal LongRunningOperationJob SetInherit(bool inherit, bool forceAllSubWebInherit, string successUrl, string failureUrl, ref bool updateRequired)
	{
		bool flag = IsInheriting != inherit;
		bool flag2 = area.Web.Webs.Count != 0;
		if (flag)
		{
			if (inherit)
			{
				if (area.IsRoot)
				{
					throw new InvalidOperationException(Resources.GetString("ErrorRootCannotInherit"));
				}
				PublishingWeb parentPublishingWeb = area.ParentPublishingWeb;
				try
				{
					SetDirectValue(GetDirectValue(parentPublishingWeb.Web), area.Web);
				}
				finally
				{
					area.CloseParentWebIfNotFromParentPool();
				}
			}
			area.SetBooleanProperty(InheritFlagPropertyName, inherit);
			updateRequired = true;
		}
		if (flag2)
		{
			if (updateRequired)
			{
				area.NeedWebUpdate = true;
				area.Update();
				updateRequired = false;
			}
			return PushPropertyDown(forceAllSubWebInherit, successUrl, failureUrl);
		}
		return null;
	}

	/// <summary>Gets the property value directly from the <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object.</summary>
	/// <param name="web">PublishingWeb object from which to get the property value.</param>
	protected abstract TValueType GetDirectValue(SPWeb web);

	/// <summary>Sets the property value directly to the <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object.</summary>
	/// <param name="value">Property value being set on the target PublishingWeb object.</param>
	/// <param name="web">PublishingWeb object upon which to set the property value.</param>
	internal abstract void SetDirectValue(TValueType value, SPWeb web);

	internal InheritableProperty()
	{
	}

	internal InheritableProperty(PublishingWeb area)
	{
		this.area = area;
	}

	internal LongRunningOperationJob PushPropertyDown(bool forceAllSubWebInherit, string successUrl, string failureUrl)
	{
		InheritableWebPropertyOperation inheritableWebPropertyOperation = new InheritableWebPropertyOperation(InheritFlagPropertyName, delegate(SPWeb webToChange, SPWeb parentWeb)
		{
			SetDirectValue(GetDirectValue(parentWeb), webToChange);
		});
		LongRunningOperationJob job;
		if (forceAllSubWebInherit)
		{
			inheritableWebPropertyOperation.ResetPropertyValue(area, successUrl, failureUrl, out job);
		}
		else
		{
			inheritableWebPropertyOperation.PushPropertyDown(area, successUrl, failureUrl, out job);
		}
		return job;
	}
}
