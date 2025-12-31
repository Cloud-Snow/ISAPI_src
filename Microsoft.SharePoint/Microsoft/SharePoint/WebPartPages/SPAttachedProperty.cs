using System;
using System.Security.Permissions;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>This class and its members are reserved for internal use and are not intended to be used directly from your code.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPAttachedProperty
{
	private object m_value;

	private bool m_isPersonalizable;

	private PersonalizationScope m_scope;

	private bool m_fixup;

	private bool m_convertServerLinksToRelative;

	/// <summary>For internal use only </summary>
	public object Value
	{
		get
		{
			return m_value;
		}
		set
		{
			m_value = value;
		}
	}

	/// <summary>For internal use only.</summary>
	public bool IsPersonalizable => m_isPersonalizable;

	/// <summary>For internal use only.</summary>
	public PersonalizationScope Scope
	{
		get
		{
			if (!m_isPersonalizable)
			{
				throw new InvalidOperationException();
			}
			return m_scope;
		}
	}

	/// <summary>For internal use only.</summary>
	public bool Fixup
	{
		get
		{
			if (!m_isPersonalizable)
			{
				throw new InvalidOperationException();
			}
			if (PersonalizationScope.Shared != m_scope)
			{
				return false;
			}
			return m_fixup;
		}
		set
		{
			m_fixup = value;
		}
	}

	/// <summary>For internal use only.</summary>
	public bool ConvertServerLinksToRelative
	{
		get
		{
			if (!m_isPersonalizable)
			{
				throw new InvalidOperationException();
			}
			if (PersonalizationScope.Shared != m_scope)
			{
				return false;
			}
			return m_convertServerLinksToRelative;
		}
		set
		{
			m_convertServerLinksToRelative = value;
		}
	}

	/// <param name="value"></param>
	/// <param name="isPersonalizable"></param>
	/// <param name="scope"></param>
	public SPAttachedProperty(object value, bool isPersonalizable, PersonalizationScope scope)
	{
		m_value = value;
		m_isPersonalizable = isPersonalizable;
		m_scope = scope;
	}
}
