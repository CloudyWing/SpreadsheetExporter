using System;
using System.Collections.Generic;
using System.Linq;
using System.Linq.Expressions;
using System.Reflection;
using CloudyWing.SpreadsheetExporter.Util;

namespace CloudyWing.SpreadsheetExporter.Templates.RecordSet;

/// <summary>
/// Represents a record set column that binds to a specific field on the record type.
/// </summary>
/// <typeparam name="TRecord">The type of the record.</typeparam>
/// <typeparam name="TField">The type of the field.</typeparam>
internal class FieldColumn<TRecord, TField> : RecordSetColumnBase<TRecord> {
    private readonly Func<TRecord, object?>? expressionAccessor;

    /// <summary>
    /// Initializes a new instance of the <see cref="FieldColumn{TRecord, TField}"/> class.
    /// </summary>
    /// <param name="fieldKey">The field key.</param>
    public FieldColumn(string fieldKey) {
        FieldKey = fieldKey;
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="FieldColumn{TRecord, TField}"/> class.
    /// </summary>
    /// <param name="fieldKeyExpression">The field key expression.</param>
    /// <exception cref="ArgumentNullException"><paramref name="fieldKeyExpression"/> is <see langword="null"/>.</exception>
    public FieldColumn(Expression<Func<TRecord, TField>> fieldKeyExpression) {
        ArgumentNullException.ThrowIfNull(fieldKeyExpression);
        FieldKey = GetFieldKeyByExpression(fieldKeyExpression);
        expressionAccessor = CreateExpressionAccessor(fieldKeyExpression);
    }

    /// <summary>
    /// Gets the field key used to extract the value from the record.
    /// </summary>
    /// <value>The field key.</value>
    public string FieldKey { get; }

    /// <summary>
    /// Gets or sets the field value generator.
    /// </summary>
    /// <value>The field value generator.</value>
    public Func<FieldContext<TRecord, TField>, object?>? FieldValueGenerator { get; set; }

    /// <summary>
    /// Gets or sets the field formula generator.
    /// </summary>
    /// <value>The field formula generator.</value>
    public Func<FieldContext<TRecord, TField>, string?>? FieldFormulaGenerator { get; set; }

    /// <summary>
    /// Gets or sets the field style generator.
    /// </summary>
    /// <value>The field style generator.</value>
    public Func<FieldContext<TRecord, TField>, CellStyle>? FieldStyleGenerator { get; set; }

    /// <summary>
    /// Gets or sets the field data validation generator.
    /// </summary>
    /// <value>The field data validation generator.</value>
    public Func<FieldContext<TRecord, TField>, DataValidation?>? FieldDataValidationGenerator { get; set; }

    /// <summary>
    /// Gets or sets the field hyperlink generator.
    /// </summary>
    /// <value>The field hyperlink generator.</value>
    public Func<FieldContext<TRecord, TField>, CellHyperlink?>? FieldHyperlinkGenerator { get; set; }

    internal override bool HasFieldValue
        => FieldValueGenerator is not null
            || (!string.IsNullOrWhiteSpace(FieldKey) && FieldFormulaGenerator is null);

    internal override bool HasFieldFormula => FieldFormulaGenerator is not null;

    internal override bool HasFieldDataValidation => FieldDataValidationGenerator is not null;

    internal override bool HasFieldHyperlink => FieldHyperlinkGenerator is not null;

    private static string GetFieldKeyByExpression(Expression<Func<TRecord, TField>> expression) {
        Stack<string> memberExpressions = [];
        if (expression.Body is ConstantExpression constant) {
            memberExpressions.Push(constant.Value as string ?? "");
        } else {
            MemberExpression? memberExpression = GetMemberExpression(expression)
                ?? throw new ArgumentException("Invalid expression.", nameof(expression));

            while (memberExpression is not null) {
                memberExpressions.Push(memberExpression.Member.Name);
                memberExpression = GetMemberExpression(memberExpression.Expression);
            }
        }
        return string.Join(".", memberExpressions);
    }

    /// <summary>
    /// Creates a null-propagating accessor from a member access chain rooted at the lambda parameter.
    /// Returns <see langword="null"/> for expressions that must be resolved by <see cref="FieldKey"/> instead.
    /// </summary>
    private static Func<TRecord, object?>? CreateExpressionAccessor(Expression<Func<TRecord, TField>> expression) {
        if (expression.Body is ConstantExpression) {
            return null;
        }

        Stack<MemberInfo> members = [];
        Expression? current = GetMemberExpression(expression);
        while (current is MemberExpression memberExpression) {
            members.Push(memberExpression.Member);
            current = memberExpression.Expression;
        }

        if (members.Count == 0 || current != expression.Parameters[0]) {
            return null;
        }

        Func<object, object?>[] getters = members
            .Select(MemberAccessorCache.GetGetter)
            .ToArray();

        return record => {
            object? value = record;
            foreach (Func<object, object?> getter in getters) {
                if (value is null) {
                    return null;
                }

                value = getter(value);
            }

            return value;
        };
    }

    private static MemberExpression? GetMemberExpression(Expression? expression) {
        return expression switch {
            MemberExpression member => member,
            LambdaExpression lambda => (lambda.Body as MemberExpression)
                ?? (lambda.Body is UnaryExpression unary ? unary.Operand as MemberExpression : null),
            _ => null
        };
    }

    /// <inheritdoc/>
    public override object? GetFieldValue(RecordContext<TRecord> recordContext) {
        if (string.IsNullOrWhiteSpace(FieldKey)) {
            return FieldValueGenerator?.Invoke(default!) ?? "";
        }

        FieldContext<TRecord, TField> fieldContext = CreateFieldContext(recordContext);

        return FieldValueGenerator?.Invoke(fieldContext) ?? fieldContext.Value;
    }

    private TResult? GetFromGenerator<TResult>(
        Func<FieldContext<TRecord, TField>, TResult?>? generator, TResult? defaultResult, RecordContext<TRecord> recordContext
    ) {
        if (generator is null) {
            return defaultResult;
        }

        if (string.IsNullOrWhiteSpace(FieldKey)) {
            return generator(default!);
        }

        FieldContext<TRecord, TField> fieldContext = CreateFieldContext(recordContext);

        return generator(fieldContext);
    }

    private FieldContext<TRecord, TField> CreateFieldContext(RecordContext<TRecord> recordContext) {
        object? rawValue = expressionAccessor is null
            ? GetValueByFieldKey(recordContext.Record)
            : expressionAccessor(recordContext.Record);

        return new FieldContext<TRecord, TField>(recordContext, FieldKey, ChangeFieldValueType(rawValue));
    }

    private object? GetValueByFieldKey(TRecord record) {
        if (DictionaryUtils.TryGetPathValue(record, FieldKey, out object? value, out IReadOnlyList<string> availablePaths)) {
            return value;
        }

        string availableProperties = string.Join(
            ", ", availablePaths.OrderBy(x => x, StringComparer.OrdinalIgnoreCase)
        );
        throw new ArgumentException(
            $"Data source does not contain property '{FieldKey}'. Available properties: {availableProperties}"
        );
    }

    private static TField ChangeFieldValueType(object? value) {
        if (value is null) {
            return default!;
        }

        Type fromType = Nullable.GetUnderlyingType(value.GetType()) ?? value.GetType();
        Type toType = Nullable.GetUnderlyingType(typeof(TField)) ?? typeof(TField);

        return toType.IsPrimitive && typeof(IConvertible).IsAssignableFrom(fromType)
            ? (TField)Convert.ChangeType(value, toType)
            : (TField)value;
    }

    /// <inheritdoc/>
    public override string? GetFieldFormula(RecordContext<TRecord> recordContext) {
        return GetFromGenerator(FieldFormulaGenerator, null, recordContext);
    }

    /// <inheritdoc/>
    public override CellStyle GetFieldStyle(RecordContext<TRecord> recordContext) {
        return GetFromGenerator(FieldStyleGenerator, SpreadsheetManager.DefaultCellStyles.FieldStyle, recordContext);
    }

    /// <inheritdoc/>
    public override DataValidation? GetFieldDataValidation(RecordContext<TRecord> recordContext) {
        return GetFromGenerator(FieldDataValidationGenerator, null, recordContext);
    }

    internal override CellHyperlink? GetFieldHyperlink(RecordContext<TRecord> recordContext) {
        return GetFromGenerator(FieldHyperlinkGenerator, null, recordContext);
    }
}
