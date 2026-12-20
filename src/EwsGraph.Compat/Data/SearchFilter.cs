namespace Microsoft.Exchange.WebServices.Data;

/// <summary>EWS search filters. Translated to OData $filter by the shim; anything Graph cannot express exactly throws.</summary>
public abstract class SearchFilter
{
    public abstract class PropertyBasedFilter : SearchFilter
    {
        protected PropertyBasedFilter() { }
        protected PropertyBasedFilter(PropertyDefinitionBase propertyDefinition) { PropertyDefinition = propertyDefinition; }
        public PropertyDefinitionBase? PropertyDefinition { get; set; }
    }

    public abstract class RelationalFilter : PropertyBasedFilter
    {
        protected RelationalFilter() { }
        protected RelationalFilter(PropertyDefinitionBase propertyDefinition, object value) : base(propertyDefinition) { Value = value; }
        protected RelationalFilter(PropertyDefinitionBase propertyDefinition, PropertyDefinitionBase otherProperty) : base(propertyDefinition) { OtherPropertyDefinition = otherProperty; }
        public object? Value { get; set; }
        public PropertyDefinitionBase? OtherPropertyDefinition { get; set; }
        internal abstract string ODataOperator { get; }
        internal abstract string NegatedOperator { get; }
    }

    public sealed class IsEqualTo : RelationalFilter
    {
        public IsEqualTo() { }
        public IsEqualTo(PropertyDefinitionBase propertyDefinition, object value) : base(propertyDefinition, value) { }
        public IsEqualTo(PropertyDefinitionBase propertyDefinition, PropertyDefinitionBase otherPropertyDefinition) : base(propertyDefinition, otherPropertyDefinition) { }
        internal override string ODataOperator => "eq";
        internal override string NegatedOperator => "ne";
    }

    public sealed class IsNotEqualTo : RelationalFilter
    {
        public IsNotEqualTo() { }
        public IsNotEqualTo(PropertyDefinitionBase propertyDefinition, object value) : base(propertyDefinition, value) { }
        internal override string ODataOperator => "ne";
        internal override string NegatedOperator => "eq";
    }

    public sealed class IsGreaterThan : RelationalFilter
    {
        public IsGreaterThan() { }
        public IsGreaterThan(PropertyDefinitionBase propertyDefinition, object value) : base(propertyDefinition, value) { }
        internal override string ODataOperator => "gt";
        internal override string NegatedOperator => "le";
    }

    public sealed class IsGreaterThanOrEqualTo : RelationalFilter
    {
        public IsGreaterThanOrEqualTo() { }
        public IsGreaterThanOrEqualTo(PropertyDefinitionBase propertyDefinition, object value) : base(propertyDefinition, value) { }
        internal override string ODataOperator => "ge";
        internal override string NegatedOperator => "lt";
    }

    public sealed class IsLessThan : RelationalFilter
    {
        public IsLessThan() { }
        public IsLessThan(PropertyDefinitionBase propertyDefinition, object value) : base(propertyDefinition, value) { }
        internal override string ODataOperator => "lt";
        internal override string NegatedOperator => "ge";
    }

    public sealed class IsLessThanOrEqualTo : RelationalFilter
    {
        public IsLessThanOrEqualTo() { }
        public IsLessThanOrEqualTo(PropertyDefinitionBase propertyDefinition, object value) : base(propertyDefinition, value) { }
        internal override string ODataOperator => "le";
        internal override string NegatedOperator => "gt";
    }

    public sealed class ContainsSubstring : PropertyBasedFilter
    {
        public ContainsSubstring() { }
        public ContainsSubstring(PropertyDefinitionBase propertyDefinition, string value)
            : this(propertyDefinition, value, ContainmentMode.Substring, ComparisonMode.IgnoreCase) { }
        public ContainsSubstring(PropertyDefinitionBase propertyDefinition, string value, ContainmentMode containmentMode, ComparisonMode comparisonMode)
            : base(propertyDefinition) { Value = value; ContainmentMode = containmentMode; ComparisonMode = comparisonMode; }
        public string? Value { get; set; }
        public ContainmentMode ContainmentMode { get; set; } = ContainmentMode.Substring;
        public ComparisonMode ComparisonMode { get; set; } = ComparisonMode.IgnoreCase;
    }

    public sealed class Exists : PropertyBasedFilter
    {
        public Exists() { }
        public Exists(PropertyDefinitionBase propertyDefinition) : base(propertyDefinition) { }
    }

    public sealed class ExcludesBitmask : PropertyBasedFilter
    {
        public ExcludesBitmask() { }
        public ExcludesBitmask(PropertyDefinitionBase propertyDefinition, int bitmask) : base(propertyDefinition) { Bitmask = bitmask; }
        public int Bitmask { get; set; }
    }

    public sealed class Not : SearchFilter
    {
        public Not() { }
        public Not(SearchFilter searchFilter) { SearchFilter = searchFilter; }
        public SearchFilter? SearchFilter { get; set; }
    }

    public sealed class SearchFilterCollection : SearchFilter, IEnumerable<SearchFilter>
    {
        private readonly List<SearchFilter> _filters = new();
        public SearchFilterCollection() { }
        public SearchFilterCollection(LogicalOperator logicalOperator) { LogicalOperator = logicalOperator; }
        public SearchFilterCollection(LogicalOperator logicalOperator, params SearchFilter[] searchFilters) : this(logicalOperator) { _filters.AddRange(searchFilters); }
        public SearchFilterCollection(LogicalOperator logicalOperator, IEnumerable<SearchFilter> searchFilters) : this(logicalOperator) { _filters.AddRange(searchFilters); }
        public LogicalOperator LogicalOperator { get; set; } = LogicalOperator.And;
        public int Count => _filters.Count;
        public SearchFilter this[int index] => _filters[index];
        public void Add(SearchFilter searchFilter) => _filters.Add(searchFilter);
        public void AddRange(IEnumerable<SearchFilter> searchFilters) => _filters.AddRange(searchFilters);
        public void Clear() => _filters.Clear();
        public IEnumerator<SearchFilter> GetEnumerator() => _filters.GetEnumerator();
        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
