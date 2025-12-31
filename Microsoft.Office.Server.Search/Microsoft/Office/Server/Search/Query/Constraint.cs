using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Query;

[KnownType(typeof(Microsoft.Office.Server.Search.Query.AndConstraintCollection))]
[KnownType(typeof(Microsoft.Office.Server.Search.Query.ContainsConstraint))]
[KnownType(typeof(Microsoft.Office.Server.Search.Query.ContainsConstraint))]
[KnownType(typeof(Microsoft.Office.Server.Search.Query.EqualsConstraint))]
[KnownType(typeof(Microsoft.Office.Server.Search.Query.GreaterThanConstraint))]
[KnownType(typeof(Microsoft.Office.Server.Search.Query.GreaterThanEqualsConstraint))]
[KnownType(typeof(Microsoft.Office.Server.Search.Query.LessThanConstraint))]
[KnownType(typeof(Microsoft.Office.Server.Search.Query.LessThanEqualsConstraint))]
[KnownType(typeof(Microsoft.Office.Server.Search.Query.NotConstraint))]
[KnownType(typeof(Microsoft.Office.Server.Search.Query.NotEqualsConstraint))]
[KnownType(typeof(Microsoft.Office.Server.Search.Query.OrConstraintCollection))]
[KnownType(typeof(Microsoft.Office.Server.Search.Query.ValueConstraint))]
[Serializable]
internal abstract class Constraint
{
}
