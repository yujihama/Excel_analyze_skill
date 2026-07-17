# Power Query and Data Model analysis

v0.3 scans candidate custom XML, custom data, mashup, model, and connection parts. When readable M text is available, it extracts query declarations, LET bindings, query-to-query dependencies, source calls, and redacted literal targets.

Binary DataMashup or Data Model containers may remain `inventory_only`. The analyzer never refreshes a query, contacts a data source, authenticates, or executes M/DAX. Data Model relationships are parsed only from readable XML candidates; binary model content remains opaque.
