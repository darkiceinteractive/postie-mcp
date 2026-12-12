// Lets TypeScript import a .md file as a string. The Text rule in wrangler.jsonc bundles it that way.
declare module "*.md" {
  const text: string;
  export default text;
}
