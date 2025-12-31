using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.SharePoint.BusinessData.Runtime;

internal class VerifyingEntityInstanceEnumerator : MarshalByRefObject, IEntityInstanceEnumerator, IEnumerator<IEntityInstance>, IDisposable, IEnumerator, ICloseable
{
	private IEntityInstanceEnumerator innerEnumerator;

	private ICollection<Identity> inputs;

	private IDictionary<Identity, bool> outputs;

	public ISharedEntityState SharedEntityState => innerEnumerator.SharedEntityState;

	public IEntityInstance Current => innerEnumerator.Current;

	object IEnumerator.Current => innerEnumerator.Current;

	internal VerifyingEntityInstanceEnumerator(IEntityInstanceEnumerator internalEnumerator, ICollection<Identity> inputChecker)
	{
		innerEnumerator = internalEnumerator;
		inputs = new List<Identity>(inputChecker);
		outputs = new Dictionary<Identity, bool>();
	}

	public void Dispose()
	{
		innerEnumerator.Dispose();
	}

	public bool MoveNext()
	{
		bool flag;
		do
		{
			flag = innerEnumerator.MoveNext();
		}
		while (flag && innerEnumerator.Current.AdapterObject == null);
		if (flag)
		{
			Identity identity = innerEnumerator.Current.GetIdentity();
			if (outputs.ContainsKey(identity))
			{
				throw new InvalidOperationException("Back-End returned duplicate items");
			}
			outputs.Add(identity, value: true);
			if (outputs.Count > inputs.Count)
			{
				throw new InvalidOperationException("Back-end returned more than the input");
			}
		}
		else if (outputs.Count < inputs.Count)
		{
			throw new PartialBulkReadException("The returned identities are not enough", null, inputs, outputs.Keys);
		}
		return flag;
	}

	public void Reset()
	{
		throw new NotSupportedException();
	}

	public void Close()
	{
		innerEnumerator.Close();
	}
}
