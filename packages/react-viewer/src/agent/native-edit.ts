import { addComment } from './comments';
import { DeckXml } from './deck-xml';
import { picture, hyperlink } from './pictures-links';
import { table } from './tables';
import { chart } from './chart-data';
import { group, connector } from './drawing-objects';
import { design } from './slide-design';
import { transition, animations } from './timing';
export function editNative(d: DeckXml) {
  const op = d.patch.native;
  switch (op.op) {
    case 'addComment':
      return addComment(d, op);
    case 'addImage':
    case 'replaceImage':
    case 'cropImage':
      return picture(d, op);
    case 'addTable':
    case 'insertTableRow':
    case 'deleteTableRow':
    case 'insertTableColumn':
    case 'deleteTableColumn':
    case 'mergeTableCells':
    case 'splitTableCell':
    case 'setCellStyle':
      return table(d, op);
    case 'addChart':
    case 'setChartData':
      return chart(d, op);
    case 'setMaster':
    case 'setLayout':
    case 'setTheme':
    case 'setSlideLayout':
    case 'setPlaceholder':
    case 'addPlaceholder':
      return design(d, op);
    case 'groupObjects':
    case 'ungroupObjects':
      return group(d, op);
    case 'addConnector':
    case 'setConnector':
      return connector(d, op);
    case 'setHyperlink':
      return hyperlink(d, op);
    case 'setTransition':
      return transition(d, op);
    case 'setAnimations':
      return animations(d, op);
    default:
      op satisfies never;
  }
}
