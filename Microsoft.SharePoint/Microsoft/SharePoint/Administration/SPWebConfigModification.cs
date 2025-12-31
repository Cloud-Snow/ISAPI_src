using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Holds modifications that are made to the web.config.</summary>
[Guid("2BE8CC87-138D-4A5F-96A7-A842D6364FA4")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPWebConfigModification : SPAutoSerializingObject
{
	/// <summary>Specifies the type of web.config modification.</summary>
	public enum SPWebConfigModificationType
	{
		/// <summary>Specifies that the web.config modification must ensure a child node of the node to which the XPath expression points. Value = 0.</summary>
		EnsureChildNode,
		/// <summary>Specifies that the web.config modification must ensure the value of a particular attribute. Value = 1.</summary>
		EnsureAttribute,
		/// <summary>Ensures a singleton node. This node is only written once, even if multiple entities register multiple instances of EnsureSection to ensure a single section. Value = 2.</summary>
		EnsureSection
	}

	[Persisted]
	private string m_Name;

	[Persisted]
	private uint m_Sequence = 65536u;

	[Persisted]
	private string m_XPath;

	[Persisted]
	private string m_Owner = string.Empty;

	[Persisted]
	private string m_Value = string.Empty;

	[Persisted]
	private SPWebConfigModificationType m_Type;

	[Persisted]
	internal string m_PreviousAttrValue = string.Empty;

	/// <summary>Gets or sets the name of the attribute or section node that should be set.</summary>
	/// <returns>A string that contains the name of the attribute or section node.</returns>
	public string Name
	{
		get
		{
			return m_Name;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException();
			}
			if (value.Length == 0)
			{
				throw new ArgumentException(SPResource.GetString("WebConfigEmptyValue", "Name"));
			}
			m_Name = value;
		}
	}

	/// <summary>Gets or sets the XPath expression that is used to locate the node that is being operated on.</summary>
	/// <returns>A string that contains an XPath expression that specifies the node. If the <see cref="P:Microsoft.SharePoint.Administration.SPWebConfigModification.Type" /> property specifies EnsureChildNode, the Path property contains the XPath expression for the parent node under which the node is created. For example, the following string specifies the path to specify for safe control entries: "/configuration/SharePoint/SafeControls".</returns>
	public string Path
	{
		get
		{
			return m_XPath;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException();
			}
			if (value.Length == 0)
			{
				throw new ArgumentException(SPResource.GetString("WebConfigEmptyValue", "Path"));
			}
			m_XPath = value;
		}
	}

	/// <summary>Gets or sets the sequence number of the modification. </summary>
	/// <returns>A 32-bit unsigned integer between 0 and 65536. This property throws an InvalidOperationException if the number is outside this range.</returns>
	public uint Sequence
	{
		get
		{
			return m_Sequence;
		}
		set
		{
			m_Sequence = value;
		}
	}

	/// <summary>Gets or sets the owner of the web.config modification. </summary>
	/// <returns>A string that specifies the owner of the modification.</returns>
	public string Owner
	{
		get
		{
			return m_Owner;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException();
			}
			m_Owner = value;
		}
	}

	/// <summary>Gets or sets the value of the item to set.</summary>
	/// <returns>If the <see cref="P:Microsoft.SharePoint.Administration.SPWebConfigModification.Type" /> property specifies EnsureChildNode, the Value property contains an XML string that represents the node to be populated as a child of the specified parent node. If the type is EnsureSection, Value contains the name of the section. If the type is EnsureAttribute, Value contains the value set in the attribute.</returns>
	public string Value
	{
		get
		{
			return m_Value;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException();
			}
			if (value.Length == 0 && Type != SPWebConfigModificationType.EnsureChildNode)
			{
				throw new ArgumentException(SPResource.GetString("WebConfigEmptyValue", "Value"));
			}
			m_Value = value;
		}
	}

	/// <summary>Gets or sets the type of modification that is implied by the class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPWebConfigModification.SPWebConfigModificationType" /> value that specifies the type of modification.</returns>
	public SPWebConfigModificationType Type
	{
		get
		{
			return m_Type;
		}
		set
		{
			m_Type = value;
		}
	}

	internal string PreviousAttrValue
	{
		get
		{
			return m_PreviousAttrValue;
		}
		set
		{
			if (value != null)
			{
				m_PreviousAttrValue = value;
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPWebConfigModification" /> class.</summary>
	public SPWebConfigModification()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPWebConfigModification" /> class based on the specified modification name and node.</summary>
	/// <param name="name">A string that contains the unique name of the modification.</param>
	/// <param name="xpath">A string that contains an XPath expression that specifies that the node that is being modified. If the web.config modification type (<see cref="T:Microsoft.SharePoint.Administration.SPWebConfigModification.SPWebConfigModificationType" />) is EnsureChildNode, the <paramref name="xpath" /> attribute specifies the XPath expression for the parent node under which the node is created: for example, "/configuration/SharePoint/SafeControls".</param>
	public SPWebConfigModification(string name, string xpath)
	{
		Name = name;
		Path = xpath;
	}

	/// <param name="obj"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool Equals(object obj)
	{
		if (obj is SPWebConfigModification sPWebConfigModification && Name.Equals(sPWebConfigModification.Name) && Path.Equals(sPWebConfigModification.Path) && Value.Equals(sPWebConfigModification.Value) && Type.Equals(sPWebConfigModification.Type) && Owner.Equals(sPWebConfigModification.Owner))
		{
			return true;
		}
		return false;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override int GetHashCode()
	{
		string text = Name + Path;
		return text.GetHashCode();
	}
}
