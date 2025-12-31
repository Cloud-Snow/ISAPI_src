using System;
using System.Collections;
using System.Runtime.Serialization;
using System.Security.Permissions;

namespace Microsoft.Office.Workflow.Actions;

[Serializable]
internal class HashtableWithPercents : Hashtable
{
	private OfficeTask _officetask;

	public override object this[object key]
	{
		get
		{
			if (!ContainsKey(key))
			{
				string text = key as string;
				if (!string.IsNullOrEmpty(text) && text.EndsWith("%", StringComparison.Ordinal))
				{
					text = text.Substring(0, text.Length - 1);
					if (base[text] is int num)
					{
						double num2 = _officetask.FutureTaskCount + _officetask.AssignedTaskCount + _officetask.InAssigningCount;
						if (num2 == 0.0)
						{
							return 0.0;
						}
						return (double)num / num2 * 100.0;
					}
				}
			}
			return base[key];
		}
		set
		{
			base[key] = value;
		}
	}

	public HashtableWithPercents()
	{
	}

	public HashtableWithPercents(OfficeTask ot)
	{
		_officetask = ot;
	}

	protected HashtableWithPercents(SerializationInfo si, StreamingContext sc)
		: base(si, sc)
	{
		if (si != null)
		{
			_officetask = (OfficeTask)si.GetValue("officetask", typeof(OfficeTask));
		}
	}

	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo si, StreamingContext sc)
	{
		base.GetObjectData(si, sc);
		si?.AddValue("officetask", _officetask);
	}
}
