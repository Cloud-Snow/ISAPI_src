using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.Infrastructure.Collections;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents the descriptors collection of the streamable fields.</summary>
public interface IStreamableFieldDescriptorCollection : Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<IStreamableFieldDescriptor>, IEnumerable<IStreamableFieldDescriptor>, IEnumerable
{
}
