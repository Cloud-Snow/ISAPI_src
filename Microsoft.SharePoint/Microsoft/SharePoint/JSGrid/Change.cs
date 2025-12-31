using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Security.Permissions;
using Microsoft.SharePoint.JsonUtilities;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JSGrid;

[DebuggerDisplay("ChangeNumber = {ChangeNumber}, Number Of Updates = {Updates.Count}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class Change : IComparable, IJsonSerializable
{
	private int _changeNumber;

	private IList<Update> _updates;

	/// <returns>Returns <see cref="T:System.Int32" />.</returns>
	public int ChangeNumber
	{
		get
		{
			return _changeNumber;
		}
		set
		{
			_changeNumber = value;
		}
	}

	/// <returns>Returns <see cref="T:System.Collections.Generic.IList`1" />.</returns>
	public IList<Update> Updates
	{
		get
		{
			if (_updates == null)
			{
				_updates = new List<Update>();
			}
			return _updates;
		}
		set
		{
			if (value == null)
			{
				value = new List<Update>();
			}
			_updates = value;
		}
	}

	/// <returns>Returns <see cref="T:System.Collections.Generic.IEnumerable`1" />.</returns>
	/// <param name="changes"></param>
	public static IEnumerable<Update> GetUpdates(IEnumerable<Change> changes)
	{
		foreach (Change change in changes)
		{
			if (change.Updates == null)
			{
				continue;
			}
			foreach (Update update in change.Updates)
			{
				yield return update;
			}
		}
	}

	/// <returns>Returns <see cref="T:System.Int32" />.</returns>
	/// <param name="obj"></param>
	public int CompareTo(object obj)
	{
		if (obj is Change change)
		{
			return ChangeNumber - change.ChangeNumber;
		}
		return 1;
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	/// <param name="s"></param>
	public string ToJson(Serializer s)
	{
		return JsonUtility.SerializeToJsonFromProperties(s, this);
	}

	public Change()
	{
	}
}
