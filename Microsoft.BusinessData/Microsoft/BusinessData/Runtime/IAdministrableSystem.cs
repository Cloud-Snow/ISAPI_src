using System.Collections.Generic;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Implement this interface to allow shims to report properties that they understand on external system and external system instance. These properties then can be displayed in a UI for the administrator to set values for them.</summary>
public interface IAdministrableSystem
{
	IList<AdministrableProperty> AdministrableLobSystemProperties { get; }

	IList<AdministrableProperty> AdministrableLobSystemInstanceProperties { get; }
}
