using System;
using Microsoft.Office.Server.Search.WebControls;

namespace Microsoft.Office.Server.Search.Query;

public interface IRefinableRuntime : IDisposable
{
	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Search.WebControls.RefinementManager" />
	/// .</returns>
	RefinementManager RefinementManager { get; set; }
}
