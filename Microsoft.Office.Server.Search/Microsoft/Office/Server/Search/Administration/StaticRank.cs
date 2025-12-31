using System.Xml;

namespace Microsoft.Office.Server.Search.Administration;

internal class StaticRank : RankingFeature
{
	protected Microsoft.Office.Server.Search.Administration.Pid _pid;

	protected float _val;

	protected float _valT;

	protected float _valN;

	protected double _valRT;

	public Microsoft.Office.Server.Search.Administration.Pid Property => _pid;

	public float Val => _val;

	public float ValT => _valT;

	public float ValN => _valN;

	public double ValRT => _valRT;

	public StaticRank(XmlNode xmlFeature, XmlNode xmlRankingModel, XmlNode xmlRankingModelFeature)
		: base(xmlFeature)
	{
		SetFeatureValue(xmlFeature, xmlRankingModel, xmlRankingModelFeature);
		if (xmlRankingModelFeature.Attributes["pid"] != null)
		{
			_pid = new Microsoft.Office.Server.Search.Administration.Pid(int.Parse(xmlRankingModelFeature.Attributes["pid"].Value));
		}
		else if (xmlFeature.Attributes["property_name"] != null)
		{
			_pid = new Microsoft.Office.Server.Search.Administration.Pid(xmlFeature.Attributes["property_name"].Value);
		}
		foreach (XmlAttribute attribute in xmlFeature.Attributes)
		{
			switch (attribute.Name)
			{
			case "raw_value":
				_val = float.Parse(attribute.Value);
				break;
			case "transformed":
				_valT = float.Parse(attribute.Value);
				break;
			case "normalized":
				_valN = float.Parse(attribute.Value);
				break;
			case "raw_value_transformed":
				_valRT = double.Parse(attribute.Value);
				break;
			}
		}
	}
}
