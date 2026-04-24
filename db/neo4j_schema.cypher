// Neo4j Schema Initialization for Financial Knowledge Graph System
// Run this script in Neo4j Browser or via neo4j-python-driver

// ============================================
// Constraints and Indexes
// ============================================

// Unique constraints for nodes
CREATE CONSTRAINT cell_id IF NOT EXISTS
FOR (c:Cell) REQUIRE c.id IS UNIQUE;

CREATE CONSTRAINT concept_id IF NOT EXISTS
FOR (c:Concept) REQUIRE c.id IS UNIQUE;

CREATE CONSTRAINT sheet_name IF NOT EXISTS
FOR (s:Sheet) REQUIRE s.name IS UNIQUE;

CREATE CONSTRAINT model_id IF NOT EXISTS
FOR (m:Model) REQUIRE m.id IS UNIQUE;

// Indexes for common queries
CREATE INDEX cell_sheet_row_col IF NOT EXISTS
FOR (c:Cell) ON (c.sheet, c.row, c.col);

CREATE INDEX cell_type IF NOT EXISTS
FOR (c:Cell) ON (c.type);

CREATE INDEX cell_confidence IF NOT EXISTS
FOR (c:Cell) ON (c.confidence);

CREATE INDEX concept_name IF NOT EXISTS
FOR (c:Concept) ON (c.name);

CREATE INDEX concept_category IF NOT EXISTS
FOR (c:Concept) ON (c.category);

// ============================================
// Full-text Search Index
// ============================================

CREATE FULLTEXT INDEX cellValueIndex IF NOT EXISTS
FOR (c:Cell) ON EACH [c.value];

CREATE FULLTEXT INDEX conceptNameIndex IF NOT EXISTS
FOR (c:Concept) ON EACH [c.name, c.description];

// ============================================
// Node Property Definitions (Documentation)
// ============================================

/*
:Cell {
  // Identification
  id: string,              // Unique: "{sheet}_{row}_{col}"
  model_id: string,        // Which financial model this belongs to

  // Location
  sheet: string,           // Sheet name (e.g., "参数输入表")
  row: integer,            // Row number (1-based)
  col: string,             // Column letter (e.g., "A", "AA")

  // Content
  value: string,           // Current cell value (as string)
  formula_raw: string,     // Original Excel formula (if any)
  data_type: string,       // "string", "number", "date", "boolean"

  // Classification
  type: string,            // "label", "value", "unit", "time_value", "head", "section_header", "item_label", "total_row"
  is_head: boolean,        // Is this a header cell?

  // Semantic categorization
  row_category: string,    // Row grouping (e.g., "工程计划")
  col_category: string,    // Column grouping (e.g., "2023年")
  time_period: string,     // For time_value type: "2023", "2024", etc.

  // Quality
  confidence: float,       // Recognition confidence (0.0 - 1.0)
  recognition_method: string, // "heuristic", "llm", "manual"

  // Metadata
  is_merged: boolean,      // Is this part of a merged cell?
  merge_range: string,     // If merged: "A1:B2"
  original_address: string // Excel address: "参数输入表!D4"
}

:Concept {
  id: string,              // Unique: "concept_{name_hash}"
  model_id: string,        // Which financial model

  name: string,            // Business concept name (e.g., "动态总投资")
  category: string,        // Category (e.g., "资金筹措", "成本费用")
  description: string,     // Optional description

  unit: string,            // Unit of measurement (e.g., "万元")
  total_value: float,      // Aggregated total value
  time_series: boolean,    // Has time series data?

  confidence: float,       // Aggregation confidence
  aggregation_method: string // "heuristic", "llm", "manual"
}

:Sheet {
  name: string,            // Sheet name
  model_id: string,        // Which financial model
  index: integer,          // Sheet order (0-based)
  purpose: string,         // LLM or manual description
  table_count: integer     // Estimated number of tables in sheet
}

:Model {
  id: string,              // UUID or file hash
  name: string,            // Model name
  file_name: string,       // Original Excel filename
  upload_time: datetime,   // When uploaded
  status: string,          // "parsing", "parsed", "error"
  cell_count: integer,     // Total cells
  concept_count: integer   // Total concepts
}
*/

// ============================================
// Relationship Types (Documentation)
// ============================================

/*
(:Cell)-[:DEPENDS_ON {
  formula: string,         // The formula creating this dependency
  dependency_type: string  // "direct", "range", "cross_sheet"
}]->(:Cell)

(:Cell)-[:SEMANTIC_PART {
  role: string,            // "name", "value", "unit", "time_value", "total"
  time_period: string      // For time_value role
}]->(:Concept)

(:Cell)-[:NEXT_CELL {direction: "right|left|up|down"}]->(:Cell)

(:Cell)-[:BELOW]->(:Cell)
(:Cell)-[:ABOVE]->(:Cell)

(:Sheet)-[:CONTAINS]->(:Cell)
(:Sheet)-[:CONTAINS]->(:Concept)

(:Model)-[:HAS_SHEET]->(:Sheet)
(:Model)-[:HAS_CELL]->(:Cell)
(:Model)-[:HAS_CONCEPT]->(:Concept)

(:Concept)-[:CALCULATES {formula: string}]->(:Concept)
(:Concept)-[:DEPENDS_ON_CONCEPT]->(:Concept)
*/

// ============================================
// Helper Functions (GDS Library Required)
// ============================================

// Note: Install GDS library in Neo4j Desktop or use APOC procedures
// for advanced graph algorithms (shortest path, centrality, etc.)

// ============================================
// Sample Queries (for reference)
// ============================================

// Find all cells in a sheet
// MATCH (c:Cell {sheet: "参数输入表"}) RETURN c ORDER BY c.row, c.col;

// Find dependencies of a cell (what it depends on)
// MATCH (c:Cell {id: "参数输入表_4_D"})-[:DEPENDS_ON]->(dep) RETURN dep;

// Find cells that depend on a cell (reverse dependency)
// MATCH (c:Cell {id: "参数输入表_4_D"})<-[:DEPENDS_ON]-(dep) RETURN dep;

// Find all concepts in a category
// MATCH (c:Concept {category: "资金筹措"}) RETURN c;

// Find concept's time series values
/*
MATCH (concept:Concept {name: "动态总投资（自主投资）"})-[:SEMANTIC_PART {role: "time_value"}]->(cell:Cell)
RETURN cell.time_period as year, cell.value as value
ORDER BY year;
*/

// Find impact path (what changes if a cell changes)
/*
MATCH path = (start:Cell {id: "参数输入表_4_D"})-[:DEPENDS_ON*1..10]->(affected:Cell)
RETURN affected.id, length(path) as distance
ORDER BY distance;
*/
