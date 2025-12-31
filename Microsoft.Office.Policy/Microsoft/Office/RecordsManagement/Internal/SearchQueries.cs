using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Xml.Serialization;

namespace Microsoft.Office.RecordsManagement.Internal;

internal class SearchQueries
{
	private List<SearchInfo> m_Query;

	internal List<SearchInfo> QueryList => m_Query;

	internal SearchQueries()
	{
		m_Query = new List<SearchInfo>();
	}

	internal string SerializeSearchQueries()
	{
		string empty = string.Empty;
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(List<SearchInfo>));
		using StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		xmlSerializer.Serialize(stringWriter, m_Query);
		return stringWriter.ToString();
	}

	internal void DeserializeSearchQueries(string queries)
	{
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(List<SearchInfo>));
		using StringReader textReader = new StringReader(queries);
		m_Query = (List<SearchInfo>)xmlSerializer.Deserialize(textReader);
	}
}
