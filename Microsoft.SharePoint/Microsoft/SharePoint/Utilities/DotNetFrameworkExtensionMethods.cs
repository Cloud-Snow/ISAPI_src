using System.Collections;
using System.Text;

namespace Microsoft.SharePoint.Utilities;

internal static class DotNetFrameworkExtensionMethods
{
	internal static string ToBitString(this BitArray bitArray)
	{
		StringBuilder stringBuilder = new StringBuilder(bitArray.Count);
		foreach (bool item in bitArray)
		{
			stringBuilder.Append(item ? 1 : 0);
		}
		return stringBuilder.ToString();
	}
}
