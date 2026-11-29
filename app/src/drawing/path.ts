/** Shapes' own outlines now live in @cells/core (the .ods reader and writer use them too). */
export {
  deletePoint,
  fitPaths,
  movePoint,
  parseSvgPath,
  pathSvg,
  pathVertices,
  presetAsPaths,
  shapeGeometry,
  type PathVertex,
} from "@cells/core"
