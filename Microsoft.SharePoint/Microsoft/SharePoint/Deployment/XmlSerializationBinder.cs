using System;
using System.Globalization;
using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Deployment;

internal class XmlSerializationBinder : SerializationBinder
{
	public override Type BindToType(string assemblyName, string typeName)
	{
		Type type = null;
		if (typeName == "ArrayList")
		{
			return Type.GetType("System.Collections.ArrayList");
		}
		if (typeName == "DictionaryEntry")
		{
			return Type.GetType("System.Collections.DictionaryEntry");
		}
		assemblyName = "Microsoft.Sharepoint";
		return Type.GetType(string.Format(CultureInfo.InvariantCulture, "Microsoft.SharePoint.{0}", new object[1] { typeName }));
	}
}
