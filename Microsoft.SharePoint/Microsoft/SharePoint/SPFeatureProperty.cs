using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a single Feature property.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPFeatureProperty
{
	private SPFeaturePropertyCollection m_propsParent;

	private string m_sName;

	private string m_sValue;

	/// <summary>Gets the name of the Feature property.</summary>
	/// <returns>A string that contains the name of the Feature property.</returns>
	public string Name => m_sName;

	/// <summary>Gets or sets the value of the Feature property.</summary>
	/// <returns>A string that contains the value of the Feature property.</returns>
	public string Value
	{
		get
		{
			return m_sValue;
		}
		set
		{
			m_sValue = value;
			if (m_propsParent != null)
			{
				m_propsParent.MarkDirty();
			}
		}
	}

	internal SPFeaturePropertyCollection ParentPropertyCollection
	{
		set
		{
			m_propsParent = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T: Microsoft.SharePoint.SPFeatureProperty" /> class based on the specified property name and value.</summary>
	/// <param name="propName">A string that specifies the name of the Feature property.</param>
	/// <param name="propValue">A string that specifies the value of the Feature property.</param>
	public SPFeatureProperty(string propName, string propValue)
		: this(null, propName, propValue)
	{
	}

	internal SPFeatureProperty(SPFeaturePropertyCollection propCollection, string propName, string propValue)
	{
		m_propsParent = propCollection;
		m_sName = propName;
		m_sValue = propValue;
	}
}
