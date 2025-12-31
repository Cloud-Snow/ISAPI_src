using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.AppPrincipalCredential", ServerTypeId = "{9c0b9f8a-d87b-431d-bc10-d0f0b4afc79c}")]
public sealed class AppPrincipalCredential : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public AppPrincipalCredential(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public static AppPrincipalCredential CreateFromKeyGroup(ClientRuntimeContext context, Guid keyGroupIdentifier)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new AppPrincipalCredential(context, new ObjectPathStaticMethod(context, "{9c0b9f8a-d87b-431d-bc10-d0f0b4afc79c}", "CreateFromKeyGroup", new object[1] { keyGroupIdentifier }));
	}

	[Remote]
	public static AppPrincipalCredential CreateFromSymmetricKey(ClientRuntimeContext context, string symmetricKey, DateTime notBefore, DateTime notAfter)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new AppPrincipalCredential(context, new ObjectPathStaticMethod(context, "{9c0b9f8a-d87b-431d-bc10-d0f0b4afc79c}", "CreateFromSymmetricKey", new object[3] { symmetricKey, notBefore, notAfter }));
	}
}
