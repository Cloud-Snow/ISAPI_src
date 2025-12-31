using System.Collections.Generic;
using System.Xml.Linq;

namespace Microsoft.Office.Server.Search.RankerTuning;

internal interface ILayer
{
	string Name { get; }

	double[] Y { get; }

	double[] Grad_xE { get; }

	void AddSink(int outputID, Microsoft.Office.Server.Search.RankerTuning.ILayer sinkLayer, int sinkLayerInputID);

	void CheckForDanglingOutputs();

	void SetObservablesFromCoffin(Microsoft.Office.Server.Search.RankerTuning.QueryData q, Microsoft.Office.Server.Search.RankerTuning.QueryDocData d);

	void StartNormalizingInputs();

	void PushRawInputValue();

	void EndNormalizingInputs();

	int GetOutputIDByName(string name);

	string GetOutputNameByID(int id);

	void FProp();

	void DecoratingFProp(XElement xe);

	List<int> GetObservedOutputs();

	void BProp();

	void SetGrad_yE(double dEdyi, int index);

	void FlushGradientAccumulators(double stepSize);

	void ResetParameters(Microsoft.Office.Server.Search.RankerTuning.Uniform u);

	string PrintParameters();

	void SetParameter(Microsoft.Office.Server.Search.RankerTuning.CoffinLiteData cd, string paramName, double val);

	double DitherTest(Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures qd, double dw);

	double DitherTest(Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures qd, Microsoft.Office.Server.Search.RankerTuning.QueryDocData qdd, double dw);

	void MoveParams(double dw);

	double DeltaEFromGradient(double dw);
}
