using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.BusinessData.Infrastructure.Collections;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Collections;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class NamedLobSystemInstanceDictionary : ReadOnlyNamedMetadataObjectDictionary<ILobSystemInstance>, INamedLobSystemInstanceDictionary, IReadOnlyNamedDictionary<ILobSystemInstance>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyDictionary<string, ILobSystemInstance>, Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<KeyValuePair<string, ILobSystemInstance>>, IEnumerable<KeyValuePair<string, ILobSystemInstance>>, IEnumerable
{
	public override KeyValuePair<string, ILobSystemInstance> this[int index] => base[index];

	public NamedLobSystemInstanceDictionary()
		: base(5)
	{
	}

	public NamedLobSystemInstanceDictionary(int size)
		: base(size)
	{
	}
}
