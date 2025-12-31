using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.BusinessData.Infrastructure.Collections;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.Infrastructure.Collections;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Collections;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class NamespacedEntityDictionaryDictionary : ReadOnlyNamedDictionary<INamedEntityDictionary>, INamespacedEntityDictionaryDictionary, IReadOnlyNamedDictionary<INamedEntityDictionary>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyDictionary<string, INamedEntityDictionary>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<KeyValuePair<string, INamedEntityDictionary>>, IEnumerable<KeyValuePair<string, INamedEntityDictionary>>, IEnumerable<IEntity>, IEnumerable
{
	public override KeyValuePair<string, INamedEntityDictionary> this[int index] => base[index];

	public int EntityCount
	{
		get
		{
			int num = 0;
			foreach (NamedEntityDictionary value in base.Values)
			{
				num += value.Count;
			}
			return num;
		}
	}

	public NamespacedEntityDictionaryDictionary()
		: base(5)
	{
	}

	public NamespacedEntityDictionaryDictionary(int size)
		: base(size)
	{
	}

	internal void AddEntity(IEntity e)
	{
		if (!TryGetValue(e.Namespace, out var value))
		{
			value = new NamedEntityDictionary();
			Set(e.Namespace, value);
		}
		if (!value.TryGetValue(e.Name, out var value2))
		{
			((NamedEntityDictionary)value).Set(e.Name, e);
			return;
		}
		throw new DuplicateMetadataObjectException(value2, "Name", ExceptionHelper.Instance);
	}

	IEnumerator<IEntity> IEnumerable<IEntity>.GetEnumerator()
	{
		List<IEntity> list = new List<IEntity>(16);
		foreach (INamedEntityDictionary value in base.Values)
		{
			list.AddRange(value.Values);
		}
		return list.GetEnumerator();
	}

	IEnumerator<IEntity> INamespacedEntityDictionaryDictionary.GetEnumerator()
	{
		return ((IEnumerable<IEntity>)this).GetEnumerator();
	}
}
