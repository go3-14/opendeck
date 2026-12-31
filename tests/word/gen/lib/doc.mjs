// Common document wrapper so each sample module only describes its content.
import {
  assemble, rootDocPart, corePart, appPart, stylesPart, settingsPart, themePart,
  makeMainDoc, sectPr, P, R, CT,
} from './ooxml.mjs';

/** The required first body paragraph: plain run, searchable name. */
export const EDIT = (name) => P(R(`EDITME paragraph for ${name}.`));

/**
 * Builds one .docx.
 *  name        file base name, e.g. '01-plain'
 *  title       core.xml title
 *  body        body XML (must start with EDIT(name))
 *  sect        sectPr XML for the final section (default: letter, 1in margins)
 *  parts       extra parts [{path,data,ct,rel?,partRels?}]
 *  docRels     extra document relationships [{id,type,target,external?}]
 *  main        { path, ct } to change the main part (template/macro variants)
 *  styles / settings  optional XML overrides (styles may be extended via extraStyles)
 *  settingsOpts       passed to the default settings builder
 *  markers     array of MK_ strings expected in the content
 */
export function buildDoc({ name, title, body, sect, parts = [], docRels = [], main, styles, extraStyles = '', settings, settingsOpts, markers = [], ext = 'docx', extraNs = '', ignorable = '' }) {
  const mainCT = main?.ct || CT.document;
  const mainPath = main?.path || 'word/document.xml';
  const sectXml = sect || sectPr();
  const mainPart = rootDocPart(mainPath, mainCT, body + sectXml);
  if (extraNs) mainPart.data = mainPart.data.replace('mc:Ignorable="', `${extraNs} mc:Ignorable="${ignorable} `);
  // rootDocPart wraps body with its own <w:body>; body already contains sectPr.
  const all = [
    mainPart,
    corePart(title),
    appPart(),
    stylesPart(styles || stdStyles(extraStyles)),
    settingsPart(settings || settingsXml(settingsOpts)),
    themePart(),
    ...parts,
  ];
  return { file: `${name}.${ext}`, bytes: assemble({ parts: all, docRels }), markers };
}

import { stdStylesXml, stdSettingsXml } from './ooxml.mjs';
const stdStyles = (extra) => stdStylesXml(extra);
const settingsXml = (opts) => stdSettingsXml(opts);

export { makeMainDoc, P, R };
