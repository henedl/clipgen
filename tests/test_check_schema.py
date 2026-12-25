"""The one checker behind agent arguments and Screenspace scan settings."""

import re

import pytest
import utils


@pytest.mark.parametrize(
    ("schema", "value", "fragment"),
    [
        ({"type": "string"}, 3, "must be of type string"),
        ({"type": "number"}, True, "must be of type number"),
        ({"type": "integer"}, 1.5, "must be of type integer"),
        ({"type": "string", "enum": ["a", "b"]}, "c", "must be one of"),
        ({"type": "number", "minimum": 0}, -1, "at least 0"),
        ({"type": "number", "maximum": 60}, float("nan"), "finite number"),
        ({"type": "number", "minimum": 0}, float("inf"), "finite number"),
        ({"type": "number", "maximum": 5}, 6, "at most 5"),
        ({"type": "number", "exclusiveMinimum": 0}, 0, "greater than 0"),
        ({"type": "string", "minLength": 1}, "", "must not be empty"),
        ({"type": "array", "minItems": 1}, [], "at least 1 item"),
        ({"type": "array", "maxItems": 1}, [1, 2], "at most 1 items"),
        ({"type": "array", "items": {"type": "string"}}, ["a", 2], "arguments[1]"),
        ({"type": "object", "required": ["a"]}, {}, "needs 'a'"),
        (
            {"type": "object", "properties": {"a": {}}, "additionalProperties": False},
            {"b": 1},
            "has no field 'b'; known fields: a",
        ),
        (
            {"type": "object", "properties": {"a": {"type": "integer"}}},
            {"a": "x"},
            "arguments.a must be of type integer",
        ),
    ],
)
def test_check_schema_refuses(schema, value, fragment):
    with pytest.raises(ValueError, match=re.escape(fragment)):
        utils.check_schema(schema, value, "arguments")
