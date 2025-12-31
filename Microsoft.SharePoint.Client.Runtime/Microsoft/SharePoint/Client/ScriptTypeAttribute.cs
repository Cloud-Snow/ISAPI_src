using System;

namespace Microsoft.SharePoint.Client;

[AttributeUsage(AttributeTargets.Class)]
public class ScriptTypeAttribute : Attribute
{
	private string m_scriptType;

	private bool m_valueObject;

	public string ScriptType
	{
		get
		{
			return m_scriptType;
		}
		set
		{
			m_scriptType = value;
		}
	}

	public string TypeAlias { get; set; }

	public bool ValueObject
	{
		get
		{
			return m_valueObject;
		}
		set
		{
			m_valueObject = value;
		}
	}

	public string ServerTypeId { get; set; }

	public ScriptTypeAttribute(string scriptType)
	{
		m_scriptType = scriptType;
	}
}
