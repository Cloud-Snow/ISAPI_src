using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.BusinessData.Infrastructure.Collections;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Infrastructure.Collections;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Collections;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class NamespacedDataClassDictionaryDictionary : ReadOnlyNamedDictionary<INamedDataClassDictionary>, INamespacedDataClassDictionaryDictionary, IReadOnlyNamedDictionary<INamedDataClassDictionary>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyDictionary<string, INamedDataClassDictionary>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<KeyValuePair<string, INamedDataClassDictionary>>, IEnumerable<KeyValuePair<string, INamedDataClassDictionary>>, IEnumerable<IDataClass>, IEnumerable
{
	public override KeyValuePair<string, INamedDataClassDictionary> this[int index] => base[index];

	public NamespacedDataClassDictionaryDictionary()
		: base(5)
	{
	}

	public NamespacedDataClassDictionaryDictionary(int size)
		: base(size)
	{
	}

	IEnumerator<IDataClass> IEnumerable<IDataClass>.GetEnumerator()
	{
		List<IDataClass> list = new List<IDataClass>(16);
		foreach (INamedDataClassDictionary value in base.Values)
		{
			list.AddRange(value.Values);
		}
		return list.GetEnumerator();
	}

	IEnumerator<IDataClass> INamespacedDataClassDictionaryDictionary.GetEnumerator()
	{
		return ((IEnumerable<IDataClass>)this).GetEnumerator();
	}
}
