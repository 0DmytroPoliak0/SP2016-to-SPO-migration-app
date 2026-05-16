# Example Migration Walkthrough

This example uses fake data and is intended to show what a small, low-risk evaluation run could look like.

## Scenario

- Source site: `https://legacy-portal.example/sites/policies`
- Destination site: `https://tenant.sharepoint.com/sites/modern-portal-sandbox`
- Goal: migrate a small set of classic policy pages into a review sandbox
- Cleanup setting: `false`

## Example Source Content

Assume the source site contains:

- 12 classic pages
- a mix of publishing page body HTML and quick links
- 3 pages with Content Editor Web Parts
- 1 page with a layout/content-type combination that needs a custom mapping

## Trial Workflow

1. Configure the source site URL and the sandbox destination site URL.
2. Leave destination cleanup disabled.
3. Run the tool interactively.
4. Let the tool enumerate pages, extract metadata, and resolve mappings.
5. Review the generated destination pages and the `Analysis/` output.

## Example Outcomes

Typical results from this kind of pilot might look like:

- 10 pages created successfully
- 1 page skipped because no mapping was configured
- 1 page created with warnings about metadata application
- quick links converted into modern Quick Links web parts on supported pages
- source page links and web part inventories added for reviewer visibility

## What To Validate After The Run

- Are the created destination page names reasonable?
- Did internal source links rewrite to the correct destination structure?
- Did page body content render cleanly after HTML normalization?
- Which classic web parts were represented as migrated content versus reviewer-only inventory?
- Which page layouts or content types need additional mapping rules?

## What This Example Demonstrates

- the tool is most effective when used first as a guided sandbox migration
- the `Analysis/` output is part of the product, not just debugging noise
- a small pilot quickly reveals where source-content variance will require custom rules
