// @ts-check
import starlight from "@astrojs/starlight";
import { defineConfig } from "astro/config";

export default defineConfig({
  site: "https://mikrosuite.com",
  base: "/sheets/docs",
  integrations: [
    starlight({
      title: "MikroSheets Docs",
      description: "End-user documentation for the local-first MikroSheets spreadsheet app.",
      favicon: "/favicon.ico",
      customCss: ["./src/styles/custom.css"],
      social: [
        {
          icon: "github",
          label: "GitHub",
          href: "https://github.com/mikaelvesavuori/mikrosheets",
        },
      ],
      sidebar: [
        {
          label: "Getting Started",
          items: [
            { label: "What is MikroSheets?", slug: "getting-started/intro" },
            { label: "Installation", slug: "getting-started/installation" },
            { label: "Your First Workbook", slug: "getting-started/first-workbook" },
          ],
        },
        {
          label: "Guides",
          items: [
            { label: "Configuration", slug: "guides/configuration" },
            { label: "Authentication", slug: "guides/authentication" },
            { label: "Deployment", slug: "guides/deployment" },
            { label: "Sheets and Cells", slug: "workbooks/sheets-and-cells" },
            { label: "Formulas", slug: "workbooks/formulas" },
            { label: "Tables and Views", slug: "workbooks/tables-and-views" },
            { label: "Import and Export", slug: "guides/import-export" },
            { label: "Comments and Revisions", slug: "guides/comments-and-revisions" },
          ],
        },
        {
          label: "Reference",
          items: [
            { label: "Comparison", slug: "reference/comparison" },
            { label: "Field Types", slug: "reference/field-types" },
            { label: "Formula Functions", slug: "reference/formula-functions" },
          ],
        },
      ],
    }),
  ],
});
