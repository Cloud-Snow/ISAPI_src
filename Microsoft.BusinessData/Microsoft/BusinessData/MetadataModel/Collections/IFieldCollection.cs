using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.Infrastructure.Collections;

namespace Microsoft.BusinessData.MetadataModel.Collections;

/// <summary>Represents the collection of fields of the current view.</summary>
public interface IFieldCollection : Microsoft.BusinessData.Infrastructure.Collections.IReadOnlyCollection<IField>, IEnumerable<IField>, IEnumerable
{
}
