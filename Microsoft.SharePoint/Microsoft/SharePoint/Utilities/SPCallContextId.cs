using System;
using System.Runtime.Remoting.Messaging;

namespace Microsoft.SharePoint.Utilities;

[Serializable]
internal class SPCallContextId : ILogicalThreadAffinative
{
	public Guid Value { get; set; }

	public static SPCallContextId Current
	{
		get
		{
			object data = CallContext.GetData("USERCODE_CALL_CONTEXT_ID_KEY");
			return data as SPCallContextId;
		}
	}

	public SPCallContextId()
	{
		Value = Guid.NewGuid();
	}

	public static void SetCurrent(SPCallContextId callContext)
	{
		CallContext.SetData("USERCODE_CALL_CONTEXT_ID_KEY", callContext);
	}

	public override string ToString()
	{
		return Value.ToString();
	}
}
