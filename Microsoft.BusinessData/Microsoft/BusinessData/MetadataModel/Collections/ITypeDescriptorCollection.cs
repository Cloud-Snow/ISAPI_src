using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.Infrastructure.Collections;

namespace Microsoft.BusinessData.MetadataModel.Collections;

/// <summary>Provides contextual information about a component, such as its container and property descriptor.</summary>
public interface ITypeDescriptorCollection : Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<ITypeDescriptor>, IEnumerable<ITypeDescriptor>, IEnumerable
{
}
