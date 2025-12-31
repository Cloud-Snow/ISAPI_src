using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Search.ContentPush;

[ScriptType("Microsoft.SharePoint.Client.Search.ContentPush.CertificateService", ServerTypeId = "{b9e0db1d-0b4c-4010-9ea5-43e1bc7041d0}")]
public sealed class CertificateService : ClientObject
{
	public CertificateService(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{b9e0db1d-0b4c-4010-9ea5-43e1bc7041d0}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public CertificateService(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public IEnumerable<byte[]> ValidContentEncryptionCertificates()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ValidContentEncryptionCertificates", null);
		context.AddQuery(clientAction);
		IEnumerable<byte[]> enumerable = new List<byte[]>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<byte[]>((IList<byte[]>)enumerable));
		return enumerable;
	}

	[Remote]
	public ClientResult<IDictionary<string, object>> CertificateSettings()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "CertificateSettings", null);
		context.AddQuery(clientAction);
		ClientResult<IDictionary<string, object>> clientResult = new ClientResult<IDictionary<string, object>>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
