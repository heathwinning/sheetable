import { autoUpdate, flip, hide, offset, shift, size, useFloating } from '@floating-ui/react-dom';
import { type ComponentProps, type Ref } from 'react';
import { createPortal } from 'react-dom';
import ReactSelect, { components, type GroupBase, type Props, type SelectInstance } from 'react-select';

const viewportPadding = 4;

const menuPositioning = [
  offset(8),
  flip({ padding: viewportPadding }),
  shift({ padding: viewportPadding }),
  size({
    padding: viewportPadding,
    apply({ availableHeight, availableWidth, rects, elements }) {
      elements.floating.style.width = `${Math.max(0, Math.min(rects.reference.width, availableWidth))}px`;
      elements.floating.style.setProperty('--select-menu-height', `${Math.max(0, availableHeight - 2)}px`);
    },
  }),
  hide(),
];

function SelectMenuPortal({ controlElement, children }: Pick<ComponentProps<typeof components.MenuPortal>, 'controlElement' | 'children'>) {
  const { refs: { setFloating }, floatingStyles, isPositioned, middlewareData } = useFloating({
    elements: { reference: controlElement },
    strategy: 'fixed',
    placement: 'bottom-start',
    middleware: menuPositioning,
    whileElementsMounted: autoUpdate,
  });

  if (!controlElement) return null;

  // Native modal dialogs are in the browser's top layer, including their menus.
  const portalTarget = controlElement.closest('dialog') ?? controlElement.ownerDocument.body;
  return createPortal(
    <div ref={setFloating} style={{
      ...floatingStyles,
      zIndex: 10001,
      visibility: isPositioned && !middlewareData.hide?.referenceHidden ? 'visible' : 'hidden',
    }}>
      {children}
    </div>,
    portalTarget,
  );
}

export default function Select<Option, IsMulti extends boolean = false, Group extends GroupBase<Option> = GroupBase<Option>>({
  ref, styles, components, ...props
}: Omit<Props<Option, IsMulti, Group>, 'menuPortalTarget' | 'menuPosition' | 'menuPlacement'> & {
  ref?: Ref<SelectInstance<Option, IsMulti, Group>>;
}) {
  return (
    <ReactSelect
      {...props}
      ref={ref}
      menuPosition="fixed"
      components={{ ...components, MenuPortal: SelectMenuPortal }}
      styles={{
        ...styles,
        // Floating UI positions the wrapper using the menu's full size.
        menu: (base, state) => ({
          ...(styles?.menu?.(base, state) ?? base),
          position: 'static',
          marginTop: 0,
          marginBottom: 0,
          overflowWrap: 'anywhere',
        }),
        menuList: (base, state) => ({
          ...(styles?.menuList?.(base, state) ?? base),
          maxHeight: `min(${state.selectProps.maxMenuHeight}px, var(--select-menu-height, 100dvh))`,
        }),
      }}
    />
  );
}
