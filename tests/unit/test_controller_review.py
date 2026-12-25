"""Desktop behavior regressions discovered while integrating the pure core."""
from copy import deepcopy
from dataclasses import asdict, replace
import json
from pathlib import Path
import tempfile
import time
import unittest

from smartgrid.core.controller import DISPLAY_SETTLE, Controller
from smartgrid.core.geometry import effective_layout
from smartgrid.core.models import (ApplicationRef, Assignment, Display, LayoutTemplate,
    Rect, SpaceProfile, Tile, WindowRecord, WindowRef)
from smartgrid.platform.fake import FakeBackend
from smartgrid.storage.repository import Repository


def record(hwnd, app='app', display='d1', state='normal'):
    return WindowRecord(WindowRef(hwnd,hwnd,f'generation:{hwnd}'),app,str(hwnd),
                        Rect(30+hwnd,40+hwnd,640,480),display,state)


class ControllerReviewTests(unittest.TestCase):
    def test_pending_launch_survives_process_reconstruction_without_automatic_movement(self):
        controller,backend=self.pending_template('d2')
        self.assertTrue(controller._pending)
        saved=Path(self.temporary.name)/'session.json'
        self.assertNotIn('window_id',saved.read_text())
        resumed=Controller(backend,Repository(self.temporary.name))
        self.assertTrue(resumed._pending);self.assertFalse(resumed.running)
        arrived=backend.add_window('slow');original=arrived.rect
        resumed.refresh();self.assertEqual(backend.windows[arrived.ref.hwnd].rect,original)
        resumed.start()
        self.assertEqual(resumed.profile('d2',0).assignments[0].window_id,arrived.ref.hwnd)
        self.assertEqual(backend.windows[arrived.ref.hwnd].display_id,'d2')
        resumed.stop()
        self.assertEqual(Repository(self.temporary.name).load_session()['pending'],[])

    def test_slow_launch_destination_remains_after_warning_threshold(self):
        controller,backend=self.pending_template()
        for pending in controller._pending.values(): pending['created']-=121
        controller.refresh();self.assertTrue(controller._pending)
        arrived=backend.add_window('slow');controller.refresh()
        self.assertEqual(controller.profile('d1',0).assignments[0].window_id,arrived.ref.hwnd)

    def test_slow_launch_warning_names_the_application_and_clears_when_it_arrives(self):
        controller,backend=self.pending_template('d2')
        controller.refresh();self.assertEqual(controller.last_error,'')
        for pending in controller._pending.values(): pending['created']-=121
        controller.refresh()
        self.assertIn('Slow app (Display 2 · Space 1 · tile 1)',controller.last_error)
        controller._last_error_at-=controller.ERROR_LIFETIME+1
        controller.refresh();self.assertIn('Slow app',controller.last_error)
        backend.add_window('slow');controller.refresh()
        self.assertEqual(controller.last_error,'')

    def test_slow_launch_warning_clears_when_its_tile_is_released(self):
        controller,backend=self.pending_template()
        for pending in controller._pending.values(): pending['created']-=121
        controller.refresh();self.assertIn('Slow app',controller.last_error)
        controller._cancel_pending()
        self.assertEqual(controller.last_error,'')

    def test_window_minimized_by_the_user_stays_minimized_after_stop_and_restart(self):
        controller,backend=self.make([record(1),record(2),record(3,'deskflow')])
        controller.start()
        backend.minimize(3);controller.refresh()
        self.assertNotIn(3,[a.window_id for a in controller.profile('d1',0).assignments if a])
        controller.stop()
        self.assertEqual(backend.windows[3].state,'minimized')
        restarted=Controller(backend,Repository(self.temporary.name));restarted.start()
        self.assertNotIn(3,[a.window_id for a in restarted.profile('d1',0).assignments if a])
        self.assertEqual(backend.windows[3].state,'minimized')

    def test_window_hidden_to_the_notification_area_stays_hidden_after_stop(self):
        controller,backend=self.make([record(1),record(2),record(3,'deskflow')])
        controller.start()
        backend.windows[3]=replace(backend.windows[3],eligible=False,exclusion_reason='Not visible');controller.refresh()
        self.assertNotIn(3,[a.window_id for a in controller.profile('d1',0).assignments if a])
        before=deepcopy(backend.windows);backend.operations.clear()
        controller.stop()
        # Tiling off touches no window: the hidden one is not shown again.
        self.assertEqual(backend.windows,before)
        self.assertFalse([o for o in backend.operations if o[0] in ('restore','show','place')])

    def test_always_floating_keeps_a_minimized_window_minimized(self):
        controller,backend=self.make([record(1),record(2),record(3,'deskflow')])
        controller.start()
        backend.minimize(3);controller.refresh()
        settings=deepcopy(controller.settings);settings.excluded_apps=['deskflow']
        controller.update_settings(settings)
        self.assertEqual(backend.windows[3].state,'minimized')

    def test_one_off_error_expires(self):
        controller,backend=self.make([record(1)])
        controller.last_error='Windows refused the window action.'
        controller.refresh();self.assertTrue(controller.last_error)
        controller._last_error_at-=controller.ERROR_LIFETIME+1
        controller.refresh();self.assertEqual(controller.last_error,'')

    def test_desktop_namespaces_preserve_groups_and_unknown_desktop_stops_movement(self):
        from dataclasses import replace
        controller,backend=self.make([record(1)])
        backend.desktop_id='first';backend.desktop_known=True
        backend.displays=[replace(d,id=d.id+'@desktop:first') for d in self.displays]
        backend.windows[1]=replace(backend.windows[1],display_id='d1@desktop:first')
        controller.refresh(auto=False);controller.start()
        first=controller.profile('d1@desktop:first',0)
        first.preset='custom';first.tiles=[Tile('all',0,0,1,1)]
        controller._save()
        backend.desktop_id='second'
        backend.displays=[replace(d,id=d.id+'@desktop:second') for d in self.displays]
        backend.windows[1]=replace(backend.windows[1],eligible=False)
        backend.windows[2]=replace(record(2,'other'),display_id='d1@desktop:second')
        controller.refresh()
        self.assertEqual(controller.profile('d1@desktop:first',0).preset,'custom')
        self.assertEqual(controller.profile('d1@desktop:second',0).assignments[0].window_id,2)
        self.assertFalse(controller.history.can_undo)
        old_window=controller.profile('d1@desktop:first',0).assignments[0].window_id
        controller.set_assignment('d1@desktop:first',1,0,Assignment('app',None,True))
        controller.arrange();controller.undo()
        self.assertEqual(controller.profile('d1@desktop:first',0).assignments[0].window_id,old_window)
        self.assertTrue(controller.draft('d1@desktop:first',1).dirty)
        operations=len(backend.operations);backend.desktop_known=False
        with self.assertRaises(ValueError): controller.arrange()
        self.assertEqual(len(backend.operations),operations)
        loaded=Repository(self.temporary.name).load_layouts()[1]
        self.assertIn(('d1@desktop:first',0),loaded)


    def test_explicit_window_actions_reject_recycled_hwnd_and_close_normally(self):
        from dataclasses import replace
        controller,backend=self.make([record(1),record(2)])
        controller.start();reference=backend.windows[1].ref
        backend.windows[1]=replace(backend.windows[1],ref=WindowRef(1,999,'replacement'))
        self.assertFalse(controller.window_action('close',reference))
        self.assertIn(1,backend.windows)
        reference=backend.windows[2].ref
        self.assertTrue(controller.window_action('maximize',reference))
        self.assertEqual(backend.windows[2].state,'maximized')
        self.assertTrue(controller.window_action('maximize',reference))
        self.assertEqual(backend.windows[2].state,'normal')
        self.assertTrue(controller.window_action('close',reference))
        self.assertNotIn(2,backend.windows)

    def test_always_floating_rule_restores_and_rule_removal_retiles(self):
        from dataclasses import replace
        controller,backend=self.make([record(1),record(2,'other')])
        original=backend.windows[1].rect
        controller.start()
        tile=backend.windows[1].rect
        controller.update_settings(replace(controller.settings,excluded_apps=['app']))
        # Off its tile, into the cascade of its display (not its old place).
        self.assertNotIn(backend.windows[1].rect,(tile,original))
        self.assertTrue(controller._in_cascade(1))
        self.assertTrue(controller._window(1).floating)
        self.assertFalse(controller._eligible(controller._window(1)))
        controller.update_settings(replace(controller.settings,excluded_apps=[]))
        controller.arrange()
        self.assertTrue(controller._eligible(controller._window(1)))
        self.assertEqual(backend.windows[1].rect,tile)
        self.assertFalse(controller._in_cascade(1))


    def test_hidden_system_lifecycle_does_not_retile_application_windows(self):
        from dataclasses import replace
        controller,backend=self.make([record(1)])
        controller.start()
        operations=len(backend.operations)
        backend.windows[99]=replace(record(99),eligible=False,exclusion_reason='Cloaked or on another Windows virtual desktop')
        controller.refresh()
        del backend.windows[99]
        controller.refresh()
        self.assertEqual(len(backend.operations),operations)

    def test_resize_preview_uses_targeted_rect_and_caches_client_minimums(self):
        from dataclasses import replace
        from unittest.mock import Mock
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        backend.min_size=Mock(return_value=(80,80))
        controller._handle_event({'type':'move_start','hwnd':1})
        # Asked once per window when the gesture starts, never on its beats.
        self.assertEqual(backend.min_size.call_count,2)
        backend.windows[1]=replace(backend.windows[1],rect=Rect(8,8,1000,1064))
        backend.discover_windows=Mock(side_effect=AssertionError('No desktop scan during preview'))
        for _ in range(5):
            controller._preview_native_drag(1)
        self.assertEqual(backend.min_size.call_count,2)
        self.assertTrue(controller.preview_rectangles)

    def resize_gesture(self, width_change):
        """Two side-by-side windows; window 1's right edge dragged by width_change."""
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        tiles={h:backend.windows[h].rect for h in (1,2)}
        controller._handle_event({'type':'move_start','hwnd':1})
        held=tiles[1]
        backend.windows[1]=replace(backend.windows[1],rect=Rect(held.x,held.y,held.width+width_change,held.height))
        controller._preview_native_drag(1)
        return controller,backend,tiles

    def live_requests(self, backend):
        return [op for op in backend.operations if op[0]=='place_live']

    def test_linked_resize_shows_neighbours_and_asks_nothing_of_them(self):
        controller,backend,tiles=self.resize_gesture(200)
        # Window 2 shrinks: shown on its future tile, nothing asked of it
        # before the release; the new gap, over its old size, is covered.
        self.assertEqual([p[2] for p in controller.preview_rectangles],[None,2])
        self.assertLess(controller.preview_rectangles[1][1].width,tiles[2].width)
        self.assertEqual(self.live_requests(backend),[])
        held=backend.windows[1].rect
        self.assertEqual(controller.preview_covers,[('d1',Rect(held.right,tiles[2].y,controller.settings.gap,tiles[2].height))])
        controller,backend,tiles=self.resize_gesture(-200)
        # Window 2 grows: shown larger, resized at the release; the held
        # window is clipped to its future tile: the new gap is covered.
        self.assertGreater(controller.preview_rectangles[1][1].width,tiles[2].width)
        self.assertEqual(self.live_requests(backend),[])
        held=controller.preview_rectangles[0][1]
        self.assertEqual(controller.preview_covers,[('d1',Rect(held.right,tiles[1].y,controller.settings.gap,tiles[1].height))])
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertEqual(controller.preview_covers,[])
        self.assertEqual(backend.windows[2].rect.x,tiles[2].x-200)

    def drag_gesture(self, controller, backend, hwnd, target, kind='move', driven=False):
        """Window hwnd dragged by its title bar until the pointer is over the
        tile target; the window itself has moved less (its centre may still
        be in its own tile). Returns the drop target shown."""
        backend.gesture_kind=lambda h:kind
        rect=backend.windows[hwnd].rect
        backend.cursor=(rect.right-40,rect.y+10)
        controller._handle_event({'type':'move_start','hwnd':hwnd})
        dx,dy=target.x+target.width//2-backend.cursor[0],target.y+20-backend.cursor[1]
        backend.cursor=(backend.cursor[0]+dx,backend.cursor[1]+dy)
        backend.windows[hwnd]=replace(backend.windows[hwnd],rect=Rect(rect.x+dx,rect.y+dy,rect.width,rect.height))
        if driven:
            self.assertTrue(controller.drive_preview())
        else:
            controller._handle_event({'type':'location','hwnd':hwnd})
        guide=controller.drag_guide
        controller._handle_event({'type':'move_end','hwnd':hwnd})
        return guide

    def test_window_growing_as_it_is_moved_is_dropped_not_resized(self):
        """An application drawing its own title bar (gesture of unknown kind)
        that takes its minimum height back as soon as it moves."""
        for step in ('grows first','grows as it moves','moves left only'):
            (Path(self.temporary.name)/'session.json').unlink(missing_ok=True)
            controller,backend=self.make([record(h,f'app{h}') for h in (1,2,3,4)])
            controller.start()
            tiles={h:backend.windows[h].rect for h in (1,2,3,4)}
            rect=tiles[4];target=tiles[3]
            self.assertEqual(rect.y,target.y)
            backend.gesture_kind=lambda h:None
            backend.cursor=(rect.right-200,rect.y+10)
            controller._handle_event({'type':'move_start','hwnd':4})
            if step=='grows first':
                backend.windows[4]=replace(backend.windows[4],rect=replace(rect,height=rect.height+214))
                controller._handle_event({'type':'location','hwnd':4})
            dx,dy=target.x+target.width//2-backend.cursor[0],0 if step=='moves left only' else 9
            backend.cursor=(backend.cursor[0]+dx,backend.cursor[1]+dy)
            backend.windows[4]=replace(backend.windows[4],rect=Rect(rect.x+dx,rect.y+dy,rect.width,rect.height+214))
            controller._last_preview=0
            controller._handle_event({'type':'location','hwnd':4})
            self.assertEqual(controller.preview_rectangles,[]);self.assertEqual(controller.preview_covers,[])
            self.assertEqual(controller.drag_guide[1],target);self.assertIn('Swap',controller.drag_guide[2])
            controller._handle_event({'type':'move_end','hwnd':4})
            self.assertEqual({h:backend.windows[h].rect for h in (1,2,3,4)},
                             {1:tiles[1],2:tiles[2],3:tiles[4],4:tiles[3]},step)
            self.assertEqual(controller.profile('d1',0).resize_tiles,[])
            self.assertIsNone(backend.cursor_clip)
            controller.stop()

    def test_button_read_at_the_start_is_passed_on(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        seen=[]
        backend.gesture_kind=lambda h,pressed=None:seen.append(pressed) or 'move'
        controller._handle_event({'type':'move_start','hwnd':1,'pressed':True})
        controller._handle_event({'type':'move_end','hwnd':1})
        controller._handle_event({'type':'move_start','hwnd':1})
        self.assertEqual(seen,[True,None])

    def test_unknown_gesture_moving_one_edge_is_still_a_resize(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        rect,other=backend.windows[1].rect,backend.windows[2].rect
        backend.gesture_kind=lambda h:None
        backend.cursor=(rect.x+300,rect.y+400)
        controller._handle_event({'type':'move_start','hwnd':1})
        backend.windows[1]=replace(backend.windows[1],rect=replace(rect,width=rect.width-150))
        controller._handle_event({'type':'location','hwnd':1})
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertEqual(backend.windows[2].rect.x,other.x-150)

    def test_drop_target_is_under_the_pointer(self):
        for driven in (False,True):
            # A new run, not the same windows found again after a restart.
            (Path(self.temporary.name)/'session.json').unlink(missing_ok=True)
            controller,backend=self.make([record(1),record(2)])
            controller.preview_driven=driven
            controller.start()
            # Window 1 is made wide, window 2 narrow.
            backend.windows[1]=replace(backend.windows[1],rect=replace(backend.windows[1].rect,width=1500))
            controller._native_resize(1,controller._tile_rects[1][1],backend.windows[1].rect,None,kind='resize')
            wide,narrow=controller._tile_rects[1][1],controller._tile_rects[2][1]
            self.assertGreater(wide.width,narrow.width*2)
            # Dragged by its title bar onto the narrow tile: its centre is
            # still in the wide one, the pointer decides.
            guide=self.drag_gesture(controller,backend,1,narrow,driven=driven)
            self.assertEqual(guide[1],narrow)
            self.assertTrue(guide[2].startswith('Swap'))
            self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments],[2,1])
            self.assertEqual(backend.windows[2].rect,wide)

    def test_no_drop_target_over_a_maximized_window(self):
        for driven in (False,True):
            (Path(self.temporary.name)/'session.json').unlink(missing_ok=True)
            controller,backend=self.make([record(1),record(2),record(3)])
            controller.preview_driven=driven
            controller.start()
            order=[a.window_id for a in controller.profile('d1',0).assignments]
            aimed=controller._tile_rects[2][1]
            # Window 3 maximized; tiled window 1 raised above it and dragged
            # onto the hidden tile of window 2.
            backend.windows[3]=replace(backend.windows[3],state='maximized',rect=Rect(0,0,1920,1080))
            controller.refresh()
            backend.gesture_kind=lambda h:'move'
            rect=backend.windows[1].rect
            backend.cursor=(rect.right-40,rect.y+10)
            controller._handle_event({'type':'move_start','hwnd':1})
            dx,dy=aimed.x+aimed.width//2-backend.cursor[0],aimed.y+20-backend.cursor[1]
            backend.cursor=(backend.cursor[0]+dx,backend.cursor[1]+dy)
            backend.windows[1]=replace(backend.windows[1],rect=Rect(rect.x+dx,rect.y+dy,rect.width,rect.height))
            if driven:
                controller.drive_preview()
            else:
                controller._handle_event({'type':'location','hwnd':1})
            self.assertIsNone(controller.drag_guide)
            controller._handle_event({'type':'move_end','hwnd':1})
            self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments],order)

    def test_gestures_follow_one_another(self):
        for driven in (False,True):
            # A new run, not the same windows found again after a restart.
            (Path(self.temporary.name)/'session.json').unlink(missing_ok=True)
            controller,backend=self.make([record(1),record(2)])
            controller.preview_driven=driven
            controller.start()
            def resize(hwnd,change):
                rect=backend.windows[hwnd].rect
                backend.gesture_kind=lambda h:'resize'
                backend.cursor=(rect.right,rect.y+100)
                controller._handle_event({'type':'move_start','hwnd':hwnd})
                backend.cursor=(rect.right+change,rect.y+100)
                backend.windows[hwnd]=replace(backend.windows[hwnd],rect=replace(rect,width=rect.width+change))
                self.assertTrue(controller.drive_preview() if driven else controller._preview_native_drag(hwnd) is None)
                self.assertTrue(controller.preview_rectangles)
                controller._handle_event({'type':'move_end','hwnd':hwnd})
                self.assertEqual(controller.preview_rectangles,[])
                self.assertIsNone(controller._preview_hwnd)
            # Resize, resize again, move, resize.
            resize(1,-200)
            self.assertEqual(backend.windows[2].rect,controller._tile_rects[2][1])
            resize(1,-100)
            self.assertEqual(backend.windows[1].rect.width,backend.windows[1].rect.width)
            self.assertEqual(backend.windows[2].rect.x,backend.windows[1].rect.right+controller.settings.gap)
            guide=self.drag_gesture(controller,backend,1,controller._tile_rects[2][1],driven=driven)
            self.assertTrue(guide and guide[2].startswith('Swap'))
            self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments],[2,1])
            self.assertEqual(controller.drag_guide,None)
            resize(2,150)
            self.assertEqual(backend.windows[1].rect.x,backend.windows[2].rect.right+controller.settings.gap)

    def test_edges_told_by_the_window_follow_the_pointer_from_the_first_pixel(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        tiles={h:backend.windows[h].rect for h in (1,2)}
        backend.gesture_kind=lambda h:'move'
        backend.grab_edges=lambda h:{'right'}
        backend.cursor=(tiles[1].right,500)
        controller._handle_event({'type':'move_start','hwnd':1})
        self.assertEqual(controller._gesture_kinds[1],'resize')
        # The pointer moved 30 px, the window not yet: the neighbour follows.
        backend.cursor=(tiles[1].right-30,500)
        controller._preview_native_drag(1)
        self.assertEqual(controller.preview_rectangles[1][1].x,tiles[2].x-30)
        self.assertEqual(controller.preview_rectangles[0][1].height,tiles[1].height)

    def limits(self, controller, hwnd, edge):
        """Where the linked resize lets hwnd's edge go: (least, most) positions."""
        from smartgrid.core.geometry import linked_resize
        profile=controller.profile('d1',0)
        index=next(i for i,a in enumerate(profile.assignments) if a and a.window_id==hwnd)
        rects=controller._profile_rects(profile)
        minimums=controller._gesture_minimums(profile,rects)
        position={'left':'x','right':'right','top':'y','bottom':'bottom'}[edge]
        return tuple(getattr(linked_resize(rects,index,edge,delta,min_sizes=minimums)[index],position) for delta in (-10**5,10**5))

    def held_edge_gesture(self, controller, backend, hwnd, edges, pointer_travel):
        """hwnd held by edges (as the window tells), the pointer going
        pointer_travel=(dx,dy) from the edge's corner; the window follows the
        pointer only as far as the clip allows."""
        rect=backend.windows[hwnd].rect
        backend.gesture_kind=lambda h:'resize'
        backend.grab_edges=lambda h:set(edges)
        px=rect.right if 'right' in edges else rect.x
        py=rect.bottom if 'bottom' in edges else rect.y
        backend.cursor=(px,py)
        controller._handle_event({'type':'move_start','hwnd':hwnd})
        clip=backend.cursor_clip
        self.assertIsNotNone(clip)
        x=min(max(px+pointer_travel[0],clip.x),clip.right-1)
        y=min(max(py+pointer_travel[1],clip.y),clip.bottom-1)
        backend.cursor=(x,y)
        dx,dy=x-px,y-py
        left=rect.x+dx if 'left' in edges else rect.x
        right=rect.right+dx if 'right' in edges else rect.right
        top=rect.y+dy if 'top' in edges else rect.y
        bottom=rect.bottom+dy if 'bottom' in edges else rect.bottom
        backend.windows[hwnd]=replace(backend.windows[hwnd],rect=Rect(left,top,right-left,bottom-top))
        controller._preview_native_drag(hwnd)
        controller._handle_event({'type':'move_end','hwnd':hwnd})
        self.assertIsNone(backend.cursor_clip)
        return clip

    def test_held_window_stops_at_the_limit_on_every_edge(self):
        from smartgrid.core.controller import FORCED_MINIMUM
        controller,backend=self.make([record(h) for h in range(1,5)])
        controller.start()
        # 2x2: window 1 top-left has neighbours right and below, 4 left and above.
        for hwnd,edge,travel,neighbour in ((1,'right',(2000,0),2),(1,'bottom',(0,2000),3),(4,'left',(-2000,0),3),(4,'top',(0,-2000),2)):
            tile=controller._tile_rects[hwnd][1]
            least,most=self.limits(controller,hwnd,edge)
            clip=self.held_edge_gesture(controller,backend,hwnd,{edge},travel)
            axis=0 if edge in ('left','right') else 1
            start=getattr(tile,{'left':'x','right':'right','top':'y','bottom':'bottom'}[edge])
            origin=(tile.right if edge=='right' else tile.x,tile.bottom if edge=='bottom' else tile.y)
            # The pointer may travel exactly as far as the edge can, both ways.
            self.assertEqual((clip.x,clip.right-1) if axis==0 else (clip.y,clip.bottom-1),
                             (origin[axis]+least-start,origin[axis]+most-start))
            # Released past the limit: the window lands exactly there, the
            # neighbour at its minimum.
            placed=backend.windows[hwnd].rect
            self.assertEqual(getattr(placed,{'left':'x','right':'right','top':'y','bottom':'bottom'}[edge]),most if edge in ('right','bottom') else least)
            size=backend.windows[neighbour].rect
            self.assertEqual(size.width if axis==0 else size.height,FORCED_MINIMUM[axis])
            controller.undo()

    def test_corner_keeps_following_the_free_axis(self):
        controller,backend=self.make([record(h) for h in range(1,5)])
        controller.start()
        tile=controller._tile_rects[1][1]
        (xl,xm),(yl,ym)=self.limits(controller,1,'right'),self.limits(controller,1,'bottom')
        # Far right, only 40 px down: x stops at its limit, y follows.
        clip=self.held_edge_gesture(controller,backend,1,{'right','bottom'},(2000,40))
        self.assertEqual((clip.x,clip.right-1),(tile.right+xl-tile.right,tile.right+xm-tile.right))
        self.assertEqual((clip.y,clip.bottom-1),(tile.bottom+yl-tile.bottom,tile.bottom+ym-tile.bottom))
        placed=backend.windows[1].rect
        self.assertEqual(placed.right,xm)
        self.assertEqual(placed.bottom,tile.bottom+40)
        self.assertEqual(backend.windows[3].rect.y,tile.bottom+40+controller.settings.gap)
        controller.undo()
        # Both axes past their limits, from the other corner of window 4.
        tile=controller._tile_rects[4][1]
        self.held_edge_gesture(controller,backend,4,{'left','top'},(-2000,-2000))
        placed=backend.windows[4].rect
        self.assertEqual((placed.x,placed.y),(self.limits(controller,4,'left')[0],self.limits(controller,4,'top')[0]))

    def test_limit_cascades_through_tiles_and_follows_the_settings(self):
        from smartgrid.core.controller import FORCED_MINIMUM
        controller,backend=self.make([record(h) for h in range(1,7)])
        controller.start()
        # 3x2: window 1's right edge pushes 2 then 3 to their minimum.
        most=self.limits(controller,1,'right')[1]
        self.held_edge_gesture(controller,backend,1,{'right'},(3000,0))
        self.assertEqual(backend.windows[1].rect.right,most)
        self.assertEqual([backend.windows[h].rect.width for h in (2,3)],[FORCED_MINIMUM[0]]*2)
        controller.undo()
        # Without forced tiling the applications' own minimums bound the edge;
        # the held window's own minimum bounds it the other way.
        controller.update_settings(replace(controller.settings,force_resize=False))
        backend.minimums[2]=(500,1);backend.minimums[1]=(400,1)
        least,most=self.limits(controller,1,'right')
        clip=self.held_edge_gesture(controller,backend,1,{'right'},(3000,0))
        self.assertEqual(backend.windows[2].rect.width,500)
        self.assertEqual(backend.windows[1].rect.right,most)
        tile=controller._tile_rects[1][1]
        self.assertEqual(clip.x,tile.right+least-tile.right)
        controller.undo()
        self.held_edge_gesture(controller,backend,1,{'right'},(-3000,0))
        self.assertEqual(backend.windows[1].rect.width,400)

    def test_edges_told_by_the_window_moving_confine_the_pointer_too(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        # The cursor on the edge (a mouse resize), the edge not told.
        backend.gesture_kind=lambda hwnd:'resize'
        tiles={h:backend.windows[h].rect for h in (1,2)}
        backend.cursor=(tiles[1].right,500)
        controller._handle_event({'type':'move_start','hwnd':1})
        self.assertIsNone(backend.cursor_clip)
        backend.cursor=(tiles[1].right+50,500)
        backend.windows[1]=replace(backend.windows[1],rect=replace(tiles[1],width=tiles[1].width+50))
        controller._preview_native_drag(1)
        self.assertEqual(backend.cursor_clip.right-1,tiles[1].right+self.limits(controller,1,'right')[1]-tiles[1].right)
        # Freed whatever ends the gesture: the window closed, tiling stopped.
        del backend.windows[1]
        controller._handle_event({'type':'destroyed','hwnd':1})
        self.assertIsNone(backend.cursor_clip)
        backend.windows[1]=record(1);controller.refresh()
        backend.cursor=(tiles[1].right,500);backend.grab_edges=lambda h:{'right'}
        controller._handle_event({'type':'move_start','hwnd':1})
        self.assertIsNotNone(backend.cursor_clip)
        controller.stop()
        self.assertIsNone(backend.cursor_clip)

    def test_ui_drives_the_preview_without_signals(self):
        import threading
        controller,backend=self.make([record(1),record(2)])
        controller.preview_driven=True
        controller.start()
        guides=[]
        controller.subscribe_guides(lambda:guides.append(list(controller.preview_rectangles)))
        tiles={h:backend.windows[h].rect for h in (1,2)}
        controller._handle_event({'type':'move_start','hwnd':1})
        # The start is told, so the UI starts its beat; the runtime previews
        # nothing itself on the window's moves.
        self.assertEqual(guides,[[]])
        backend.windows[1]=replace(backend.windows[1],rect=replace(tiles[1],width=tiles[1].width-200))
        controller._handle_event({'type':'location','hwnd':1})
        self.assertFalse(controller.preview_rectangles)
        self.assertTrue(controller.drive_preview())
        self.assertEqual(controller.preview_rectangles[1][1].x,tiles[2].x-200)
        self.assertEqual(len(guides),1)
        # Nothing moved: nothing to draw. Runtime busy: the next frame will do.
        self.assertFalse(controller.drive_preview())
        with controller._lock:
            result=[]
            thread=threading.Thread(target=lambda:result.append(controller.drive_preview()));thread.start();thread.join()
            self.assertEqual(result,[False])
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertIsNone(controller._preview_hwnd)
        self.assertFalse(controller.drive_preview())

    def test_release_leaves_windows_already_in_their_tiles_alone(self):
        controller,backend,tiles=self.resize_gesture(-200)
        images=[]
        controller.subscribe_guides(lambda:images.append(list(controller.preview_rectangles)))
        done=len(backend.operations)
        controller._handle_event({'type':'move_end','hwnd':1})
        # Both windows followed the gesture: no placement, no settling wait.
        self.assertEqual([op for op in backend.operations[done:] if op[0]=='place'],[])
        self.assertEqual(controller._tile_rects[2][1],backend.windows[2].rect)
        # Window 2's image went as soon as it was found in its tile, before the end.
        self.assertNotIn(2,[p[2] for p in images[0]])
        self.assertTrue(controller.profile('d1',0).resize_tiles)

    def test_partly_filled_grid_keeps_its_resized_geometry(self):
        # Five windows in a 3x2 grid: the sixth tile is empty.
        controller,backend=self.make([record(h) for h in range(1,6)])
        controller.start()
        held=backend.windows[1].rect
        controller._handle_event({'type':'move_start','hwnd':1})
        backend.windows[1]=replace(backend.windows[1],rect=replace(held,width=held.width-200))
        controller._preview_native_drag(1)
        previewed=[p[1] for p in controller.preview_rectangles]
        self.assertEqual(len(previewed),6)
        controller._handle_event({'type':'move_end','hwnd':1})
        profile=controller.profile('d1',0)
        self.assertEqual(len(profile.resize_tiles),6)
        self.assertEqual(controller._profile_rects(profile),previewed)
        self.assertEqual(backend.windows[2].rect,previewed[1])

    def test_custom_layout_with_empty_tiles_keeps_its_resized_geometry(self):
        controller,backend=self.make([record(1),record(2)])
        profile=controller.profile('d1',0)
        profile.preset='custom'
        profile.tiles=[Tile('a',0,0,.5,.5),Tile('b',.5,0,.5,.5),Tile('c',0,.5,.5,.5),Tile('d',.5,.5,.5,.5)]
        controller.start()
        held=backend.windows[1].rect
        controller._handle_event({'type':'move_start','hwnd':1})
        backend.windows[1]=replace(backend.windows[1],rect=replace(held,width=held.width-200))
        controller._preview_native_drag(1)
        previewed=[p[1] for p in controller.preview_rectangles]
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertEqual(controller._profile_rects(controller.profile('d1',0)),previewed)
        self.assertEqual(backend.windows[2].rect,previewed[1])

    def test_an_edge_drag_moves_the_neighbours_from_its_first_pixels(self):
        controller,backend=self.make([record(1),record(2)])
        backend.gesture_kind=lambda hwnd:'resize'
        controller.start()
        tiles={h:backend.windows[h].rect for h in (1,2)}
        controller._handle_event({'type':'move_start','hwnd':1})
        backend.windows[1]=replace(backend.windows[1],rect=replace(tiles[1],width=tiles[1].width-3))
        controller._preview_native_drag(1)
        self.assertIsNone(controller.drag_guide)
        self.assertEqual(controller.preview_rectangles[1][1].x,tiles[2].x-3)
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertEqual(backend.windows[2].rect.x,tiles[2].x-3)
        self.assertTrue(controller.profile('d1',0).resize_tiles)

    def test_preview_follows_the_pointer_past_a_slow_window(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        # The cursor on the edge (a mouse resize), the edge not told.
        backend.gesture_kind=lambda hwnd:'resize'
        tiles={h:backend.windows[h].rect for h in (1,2)}
        backend.cursor=(tiles[1].right,500)
        controller._handle_event({'type':'move_start','hwnd':1})
        # The pointer tells nothing before the window says which edge is held.
        backend.cursor=(tiles[1].right-60,500)
        controller._preview_native_drag(1)
        self.assertFalse(controller.preview_rectangles)
        # The window followed the first 100 px; the pointer went on 150 more
        # (a slow application, or one at its minimum size).
        backend.cursor=(tiles[1].right-100,500)
        backend.windows[1]=replace(backend.windows[1],rect=replace(tiles[1],width=tiles[1].width-100))
        controller._preview_native_drag(1)
        self.assertEqual(controller.preview_rectangles[1][1].x,tiles[2].x-100)
        backend.cursor=(tiles[1].right-250,540)
        controller._preview_native_drag(1)
        self.assertEqual(controller.preview_rectangles[1][1].x,tiles[2].x-250)
        # Only the edge the gesture moves follows the pointer: not the bottom.
        self.assertEqual(controller.preview_rectangles[0][1].height,tiles[1].height)
        # The window catching up part of the way does not pull the preview back.
        backend.windows[1]=replace(backend.windows[1],rect=replace(tiles[1],width=tiles[1].width-150))
        controller._preview_native_drag(1)
        self.assertEqual(controller.preview_rectangles[1][1].x,tiles[2].x-250)
        # The release ends where the images showed; the held window is put there.
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertEqual(backend.windows[2].rect.x,tiles[2].x-250)
        self.assertEqual(backend.windows[1].rect.width,tiles[1].width-250)

    def test_release_takes_the_window_where_windows_left_it(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        tiles={h:backend.windows[h].rect for h in (1,2)}
        backend.cursor=(tiles[1].right,500)
        controller._handle_event({'type':'move_start','hwnd':1})
        backend.cursor=(tiles[1].right-200,500)
        backend.windows[1]=replace(backend.windows[1],rect=replace(tiles[1],width=tiles[1].width-200))
        controller._preview_native_drag(1)
        # Released with a flick: the window went 5 px further than previewed.
        backend.windows[1]=replace(backend.windows[1],rect=replace(tiles[1],width=tiles[1].width-205))
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertEqual(backend.windows[1].rect.width,tiles[1].width-205)
        self.assertEqual(backend.windows[2].rect.x,tiles[2].x-205)
        # Escape: Windows puts the window back although the pointer is far away.
        controller._handle_event({'type':'move_start','hwnd':1})
        held=backend.windows[1].rect
        backend.cursor=(held.right-200,500)
        backend.windows[1]=replace(backend.windows[1],rect=replace(held,width=held.width-200))
        controller._preview_native_drag(1)
        backend.windows[1]=replace(backend.windows[1],rect=held)
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertEqual(backend.windows[1].rect,held)
        self.assertEqual(backend.windows[2].rect.x,tiles[2].x-205)

    def test_gesture_is_previewed_between_events(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        controller.start_runtime()
        try:
            held=backend.windows[1].rect
            controller._enqueue_event({'type':'move_start','hwnd':1})
            deadline=time.monotonic()+2
            while 1 not in controller._interacting and time.monotonic()<deadline:
                time.sleep(.01)
            # The window changes without any event reaching the queue.
            backend.windows[1]=replace(backend.windows[1],rect=replace(held,width=held.width-200))
            while not controller.preview_rectangles and time.monotonic()<deadline:
                time.sleep(.01)
            self.assertTrue(controller.preview_rectangles)
        finally:
            controller.quit()

    def test_linked_resize_release_places_neighbours_and_undo_restores_them(self):
        controller,backend,tiles=self.resize_gesture(-200)
        target=controller.preview_rectangles[1][1]
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertEqual(backend.windows[2].rect,target)
        self.assertTrue(controller.profile('d1',0).resize_tiles)
        self.assertEqual(controller.preview_rectangles,[])
        self.assertFalse(controller.motion_events)
        controller.undo()
        self.assertEqual(backend.windows[2].rect,tiles[2])

    def test_cancelled_linked_resize_leaves_neighbours_in_their_tiles(self):
        controller,backend,tiles=self.resize_gesture(-200)
        # Escape: Windows puts the held window back where it was.
        backend.windows[1]=replace(backend.windows[1],rect=tiles[1])
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertEqual(backend.windows[2].rect,tiles[2])
        self.assertFalse(controller.profile('d1',0).resize_tiles)
        self.assertEqual(controller.preview_rectangles,[])

    def test_neighbours_follow_back_to_the_start_size(self):
        controller,backend,tiles=self.resize_gesture(-200)
        backend.windows[1]=replace(backend.windows[1],rect=tiles[1])
        controller._preview_native_drag(1)
        self.assertEqual(controller.preview_rectangles[1][1],tiles[2])

    def test_window_closed_during_linked_resize_ends_the_gesture(self):
        controller,backend,tiles=self.resize_gesture(-200)
        del backend.windows[1]
        controller._handle_event({'type':'destroyed','hwnd':1})
        self.assertFalse(controller._interacting)
        self.assertEqual(controller.preview_rectangles,[])
        self.assertEqual(self.live_requests(backend),[])

    def test_minimized_neighbour_is_not_shown_during_linked_resize(self):
        controller,backend=self.make([record(1),record(2),record(3)])
        controller.start()
        held=backend.windows[1].rect
        backend.windows[3]=replace(backend.windows[3],state='minimized')
        controller.refresh(auto=False)
        controller._handle_event({'type':'move_start','hwnd':1})
        backend.windows[1]=replace(backend.windows[1],rect=Rect(held.x,held.y,held.width-200,held.height))
        controller._preview_native_drag(1)
        self.assertNotIn(3,[p[2] for p in controller.preview_rectangles])

    def test_linked_resize_takes_the_drop_target_of_its_first_pixels_away(self):
        controller,backend,tiles=self.resize_gesture(3)
        self.assertIsNotNone(controller.drag_guide)
        backend.windows[1]=replace(backend.windows[1],rect=replace(tiles[1],width=tiles[1].width-200))
        controller._preview_native_drag(1)
        self.assertTrue(controller.preview_rectangles)
        self.assertIsNone(controller.drag_guide)

    def test_failed_arrangement_still_ends_the_linked_resize(self):
        controller,backend,tiles=self.resize_gesture(-200)
        backend.desktop_known=False
        with self.assertRaises(ValueError):
            controller._handle_event({'type':'move_end','hwnd':1})
        self.assertEqual(controller.preview_rectangles,[])
        self.assertEqual(backend.windows[2].rect,tiles[2])

    def test_neighbour_maximized_during_linked_resize_is_left_alone(self):
        controller,backend,tiles=self.resize_gesture(-200)
        # Maximized since the last scan: its record still says normal.
        backend.windows[2]=replace(backend.windows[2],state='maximized')
        backend.windows[1]=replace(backend.windows[1],rect=tiles[1])
        backend.discover_windows=lambda:[replace(w,state='normal') if w.ref.hwnd==2 else w for w in backend.windows.values()]
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertEqual(backend.windows[2].state,'maximized')

    def test_classic_layout_grows_and_shrinks_and_toggle_leaves_in_place(self):
        controller,backend=self.make([record(1)])
        original=deepcopy(backend.windows[1])
        controller.profile('d1',0).preset='5x5'
        controller.handle_action('toggle')
        self.assertEqual(len(controller.resolved_rects('d1',0)),1)
        self.assertGreater(backend.windows[1].rect.width,1800)
        for hwnd in range(2,7):
            backend.windows[hwnd]=record(hwnd)
        controller.refresh()
        self.assertEqual(len(controller.resolved_rects('d1',0)),6)
        for hwnd in range(2,7):
            del backend.windows[hwnd]
        controller.refresh()
        self.assertEqual(len(controller.resolved_rects('d1',0)),1)
        tiled=backend.windows[1].rect
        controller.handle_action('toggle')
        self.assertFalse(controller.running)
        self.assertEqual(backend.windows[1].rect,tiled);self.assertNotEqual(tiled,original.rect)
        self.assertEqual(controller.status,'Tiling off — windows left in place.')

    def test_empty_desktop_activation_and_tiling_off_do_not_quit_application(self):
        from smartgrid.core.controller import DEFAULT_HOTKEYS
        controller,backend=self.make()
        controller.start()
        self.assertEqual(controller.last_result.placed,[])
        self.assertNotIn('stop',DEFAULT_HOTKEYS);self.assertNotIn('Ctrl+Alt+Q',DEFAULT_HOTKEYS.values())
        self.assertEqual(DEFAULT_HOTKEYS['redo'],'Ctrl+Alt+Y')
        # The retired action does nothing; the Tiling switch turns it off.
        controller.handle_action('stop')
        self.assertTrue(controller.running)
        controller.handle_action('toggle')
        self.assertFalse(controller.running)
        self.assertFalse(controller._closed)

    def test_saved_classic_layout_collapses_empty_unpinned_tiles(self):
        controller,backend=self.make([record(1)])
        controller.templates=[LayoutTemplate('t','Sparse','5x5',assignments=[None,None,Assignment('app',1)])]
        controller.restore_template('t','d1',0)
        self.assertEqual(len(controller.profile('d1',0).assignments),1)
        self.assertGreater(backend.windows[1].rect.width,1800)

    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.displays = [Display('d1','Primary',Rect(0,0,1920,1080),primary=True),
                         Display('d2','Secondary',Rect(1920,0,1600,900))]

    def late_start(self, travel):
        """Window 1 (2x1) held by its right edge; the runtime handles the
        start when the window has already grown by travel, the event telling
        where the window and the pointer were when Windows started it."""
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        backend.grab_edges=lambda h:{'right'}
        tile=backend.windows[1].rect
        backend.windows[1]=replace(backend.windows[1],rect=replace(tile,width=tile.width+travel))
        backend.cursor=(tile.right+travel,500)
        controller._handle_event({'type':'move_start','hwnd':1,'rect':tile,'cursor':(tile.right,500)})
        return controller,backend,tile

    def test_a_gesture_handled_late_loses_nothing_at_the_release(self):
        controller,backend,tile=self.late_start(60)
        backend.windows[1]=replace(backend.windows[1],rect=replace(tile,width=tile.width+200))
        backend.cursor=(tile.right+200,500)
        controller._preview_native_drag(1)
        self.assertEqual(controller.preview_rectangles[0][1].right,tile.right+200)
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertEqual(backend.windows[1].rect.right,tile.right+200)

    def test_undo_after_a_gesture_handled_late_puts_the_window_back_in_its_tile(self):
        controller,backend,tile=self.late_start(60)
        backend.windows[1]=replace(backend.windows[1],rect=replace(tile,width=tile.width+200))
        backend.cursor=(tile.right+200,500)
        controller._preview_native_drag(1)
        controller._handle_event({'type':'move_end','hwnd':1})
        controller.undo()
        self.assertEqual(backend.windows[1].rect,tile)

    def test_escape_cancels_a_gesture_handled_late(self):
        controller,backend,tile=self.late_start(40)
        backend.windows[1]=replace(backend.windows[1],rect=replace(tile,width=tile.width+300))
        backend.cursor=(tile.right+300,500)
        controller._preview_native_drag(1)
        # Escape: Windows puts the window back; the pointer stays.
        backend.windows[1]=replace(backend.windows[1],rect=tile)
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertEqual(backend.windows[1].rect,tile)
        self.assertFalse(controller.profile('d1',0).resize_tiles)

    def test_release_keeps_the_minimums_of_the_preview(self):
        controller,backend=self.make([record(1),record(2)])
        controller.settings.force_resize=False
        controller.start()
        backend.grab_edges=lambda h:{'right'}
        answers=iter([(1,1),(1,1)])
        # Busy at the start (no answer), then 700 px: the preview's stays.
        backend.min_size=lambda h:next(answers,(700,100) if h==2 else (1,1))
        tile=backend.windows[1].rect
        backend.cursor=(tile.right,500)
        controller._handle_event({'type':'move_start','hwnd':1})
        backend.cursor=(tile.right+600,500)
        backend.windows[1]=replace(backend.windows[1],rect=replace(tile,width=tile.width+600))
        controller._preview_native_drag(1)
        preview=[p[1] for p in controller.preview_rectangles]
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertEqual([backend.windows[h].rect for h in (1,2)],preview)

    def test_an_outer_edge_does_not_hold_the_pointer_still(self):
        controller,backend=self.make([record(h,f'app{h}') for h in range(1,5)])
        controller.start()
        held=max(backend.windows,key=lambda h:(backend.windows[h].rect.right,backend.windows[h].rect.bottom))
        tile=backend.windows[held].rect
        backend.grab_edges=lambda h:{'right','bottom'}
        backend.cursor=(tile.right,tile.bottom)
        controller._handle_event({'type':'move_start','hwnd':held})
        area=self.displays[0].work_area
        self.assertEqual(backend.cursor_clip,Rect(area.x,area.y,area.width,area.height))
        # Past its tile, the window is covered up to it.
        backend.windows[held]=replace(backend.windows[held],rect=replace(tile,width=tile.width-100))
        backend.cursor=(tile.right-100,tile.bottom)
        controller._preview_native_drag(held)
        self.assertIn(('d1',Rect(tile.right-100,tile.y,100,tile.height)),controller.preview_covers)

    def test_nothing_is_rescanned_during_a_gesture_and_new_windows_join_at_the_release(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        controller._suppress_events_until=0
        backend.grab_edges=lambda h:{'right'}
        tile=backend.windows[1].rect
        backend.cursor=(tile.right,500)
        controller._handle_event({'type':'move_start','hwnd':1})
        scans=[];discover=backend.discover_windows
        backend.discover_windows=lambda:(scans.append(1),discover())[1]
        backend.windows[3]=record(3,'new')
        for kind in ('created','shown','reconcile','hidden','minimized'):
            controller._last_reconcile=0
            controller._handle_event({'type':kind,'hwnd':3})
        self.assertEqual(scans,[])
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertIn(3,[a.window_id for a in controller.profile('d1',0).assignments if a])

    def test_a_window_closed_during_a_resize_does_not_change_the_resize(self):
        controller,backend=self.make([record(h,f'app{h}') for h in (1,2,3)])
        controller.start()
        controller._suppress_events_until=0
        backend.grab_edges=lambda h:{'right'}
        tile=backend.windows[1].rect
        backend.cursor=(tile.right,500)
        controller._handle_event({'type':'move_start','hwnd':1})
        backend.cursor=(tile.right+100,500)
        backend.windows[1]=replace(backend.windows[1],rect=replace(tile,width=tile.width+100))
        controller._preview_native_drag(1)
        preview=[p[1] for p in controller.preview_rectangles]
        del backend.windows[3]
        controller._handle_event({'type':'destroyed','hwnd':3})
        controller._handle_event({'type':'move_end','hwnd':1})
        # Made for the three tiles shown; back when three windows are.
        backend.windows[3]=record(3,'app3');controller.refresh()
        self.assertEqual([backend.windows[h].rect for h in (1,2,3)],preview)

    def test_a_drag_to_another_display_survives_a_window_opened_meanwhile(self):
        controller,backend=self.make([record(1),record(2),record(3,'app','d2')])
        backend.gesture_kind=lambda hwnd:'move'
        controller.start()
        controller._suppress_events_until=0
        controller._handle_event({'type':'move_start','hwnd':1})
        backend.windows[9]=replace(record(9,'tooltip'),eligible=False)
        controller._handle_event({'type':'created','hwnd':9})
        backend.windows[1]=replace(backend.windows[1],rect=Rect(2200,100,640,480),display_id='d2')
        backend.cursor=(2500,300)
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertIn(1,[a.window_id for a in controller.profile('d2',0).assignments if a])

    def test_shortcuts_that_move_windows_wait_for_the_release(self):
        for action in ('arrange','undo','space2','float','swap','toggle','pause'):
            controller,backend=self.make([record(1),record(2)])
            controller.start()
            backend.grab_edges=lambda h:{'right'}
            tile=backend.windows[1].rect
            backend.cursor=(tile.right,500)
            controller._handle_event({'type':'move_start','hwnd':1})
            backend.foreground_hwnd=1
            operations=len(backend.operations)
            controller.handle_action(action)
            self.assertEqual(backend.operations[operations:],[],action)
            self.assertEqual(controller.active_spaces['d1'],0,action)
            self.assertIsNone(controller._swap_snapshot,action)
            self.assertNotIn(1,controller._floating,action)
            self.assertTrue(controller.running and not controller.paused,action)

    def test_a_resize_is_the_layout_remembered_for_its_preset(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        backend.grab_edges=lambda h:{'right'}
        tile=backend.windows[1].rect
        backend.cursor=(tile.right,500)
        controller._handle_event({'type':'move_start','hwnd':1})
        backend.cursor=(tile.right+200,500)
        backend.windows[1]=replace(backend.windows[1],rect=replace(tile,width=tile.width+200))
        controller._preview_native_drag(1)
        controller._handle_event({'type':'move_end','hwnd':1})
        profile=controller.profile('d1',0)
        self.assertEqual(controller.repository.get_variant('d1',0,profile.preset).resize_tiles,profile.resize_tiles)

    def test_a_window_opened_just_after_an_arrangement_joins_at_the_release(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        backend.grab_edges=lambda h:{'right'}
        tile=backend.windows[1].rect
        backend.cursor=(tile.right,500)
        controller._handle_event({'type':'move_start','hwnd':1})
        # Within the quiet time after an arrangement: the event is not seen.
        controller._suppress_events_until=time.monotonic()+60
        backend.windows[3]=record(3,'new')
        controller._handle_event({'type':'created','hwnd':3})
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertIn(3,[a.window_id for a in controller.profile('d1',0).assignments if a])

    def test_the_held_window_takes_no_lock_from_the_event_thread(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        controller._enqueue_event({'type':'move_start','hwnd':1})
        guarded=[];controller._guard_slots=lambda only=None:guarded.append(only)
        controller._enqueue_event({'type':'location','hwnd':1})
        self.assertEqual(guarded,[])

    def test_cover_colour_is_read_where_nothing_moves(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        backend.grab_edges=lambda h:{'right'}
        tile=backend.windows[1].rect
        backend.cursor=(tile.right,500)
        controller._handle_event({'type':'move_start','hwnd':1})
        # Read at the start, in the margin along the other tile (the only gap
        # touches the held window and its outline).
        display,strip=controller.preview_gap
        other=backend.windows[2].rect
        self.assertTrue(strip.x>=other.x and strip.right<=other.right)

    def test_keyboard_sizing_is_followed_by_the_window_and_kept(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        tile=backend.windows[1].rect
        # Alt+Space, Size: the cursor in the middle (kind unknown), then on the edge.
        backend.cursor=(tile.x+tile.width//2,tile.y+tile.height//2)
        controller._handle_event({'type':'move_start','hwnd':1})
        backend.cursor=(tile.right+120,tile.y+tile.height//2)
        backend.windows[1]=replace(backend.windows[1],rect=replace(tile,width=tile.width+120))
        controller._preview_native_drag(1)
        self.assertEqual(controller.preview_rectangles[0][1].right,tile.right+120)
        # Held at the limit like a mouse resize, from where the pointer is.
        self.assertEqual(backend.cursor_clip.right-1,tile.right+self.limits(controller,1,'right')[1]-tile.right)
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertEqual(backend.windows[1].rect.right,tile.right+120)

    def test_pause_frees_the_pointer(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        backend.grab_edges=lambda h:{'right'}
        tile=backend.windows[1].rect
        backend.cursor=(tile.right,500)
        controller._handle_event({'type':'move_start','hwnd':1})
        self.assertIsNotNone(backend.cursor_clip)
        controller.pause()
        self.assertIsNone(backend.cursor_clip)

    def test_release_below_the_minimum_is_forced_at_once(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        backend.grab_edges=lambda h:{'right'}
        backend.min_size=lambda h:(900,100) if h==2 else (1,1)
        tile=backend.windows[1].rect
        backend.cursor=(tile.right,500)
        controller._handle_event({'type':'move_start','hwnd':1})
        backend.cursor=(tile.right+400,500)
        backend.windows[1]=replace(backend.windows[1],rect=replace(tile,width=tile.width+400))
        controller._preview_native_drag(1)
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertNotIn(2,[op[1] for op in backend.operations if op[0]=='place_live'])

    def test_the_ui_beat_never_waits_for_an_application(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        controller._interaction_minimums.clear()
        asked=[];backend.min_size=lambda h:asked.append(h) or (1,1)
        controller._driving=True
        try:
            controller._gesture_minimums(controller.profile('d1',0),controller._profile_rects(controller.profile('d1',0)))
        finally:
            controller._driving=False
        self.assertEqual(asked,[])

    def test_a_gesture_never_ended_is_ended_after_two_minutes(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        controller._handle_event({'type':'move_start','hwnd':1})
        controller._end_stale_gestures()
        self.assertIn(1,controller._interacting)
        controller._interaction_started[1]-=121
        # Still held: a long resize goes on.
        backend.mouse_pressed=True
        controller._end_stale_gestures()
        self.assertIn(1,controller._interacting)
        backend.mouse_pressed=False
        controller._end_stale_gestures()
        self.assertFalse(controller._interacting)

    def make(self, windows=(), apps=()):
        backend = FakeBackend(self.displays, windows, apps)
        controller = Controller(backend,Repository(self.temporary.name))
        return controller,backend

    def test_compaction_keeps_absent_pin_at_original_slot(self):
        controller,backend = self.make([record(1)])
        controller.profiles[('d1',0)] = SpaceProfile('d1',0,assignments=[None,None,None,Assignment('missing',None,True)])
        controller.start()
        self.assertEqual(controller.profile('d1',0).assignments[3],Assignment('missing',None,True))
        self.assertEqual(controller.profile('d1',0).assignments[0].window_id,1)

    def test_hidden_windows_leave_no_empty_reserved_tiles(self):
        controller,backend = self.make([record(h,f'app{h}') for h in range(1,4)])
        controller.start()
        for hwnd in (4,5):
            backend.windows[hwnd]=record(hwnd,'teams')
        controller.refresh()
        self.assertEqual(len(controller.profile('d1',0).assignments),5)
        # Teams hides its call windows instead of closing them.
        for hwnd in (4,5):
            backend.windows[hwnd]=replace(backend.windows[hwnd],eligible=False,exclusion_reason='Not visible')
        controller.refresh()
        self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments],[1,2,3])
        backend.windows[6]=record(6,'other')
        controller.refresh()
        del backend.windows[6],backend.windows[4],backend.windows[5]
        controller.refresh()
        self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments],[1,2,3])

    def test_window_excluded_by_its_new_title_frees_its_tile(self):
        controller,backend = self.make([record(1),record(2,'teams')])
        controller.start()
        backend.windows[2]=replace(backend.windows[2],title='Meeting with Alex | Microsoft Teams')
        controller.refresh()
        self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments],[1])
        backend.windows[2]=replace(backend.windows[2],title='Chat | Microsoft Teams')
        controller.refresh()
        self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments],[1,2])

    def test_small_windows_are_not_tiled_until_they_grow(self):
        controller,backend = self.make([record(1)])
        backend.windows[2]=replace(record(2,'bar'),rect=Rect(800,0,600,60))
        controller.start()
        self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments],[1])
        backend.windows[2]=replace(backend.windows[2],rect=Rect(800,0,600,400))
        controller.refresh()
        self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments],[1,2])

    def test_window_in_a_small_tile_stays_tiled(self):
        controller,backend = self.make([record(h,f'app{h}') for h in range(1,4)])
        controller.start()
        backend.windows[1]=replace(backend.windows[1],rect=Rect(0,0,170,170))
        controller.refresh()
        self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments],[1,2,3])

    def test_duplicate_app_reservation_cannot_steal_explicit_binding(self):
        controller,backend = self.make([record(1),record(2)])
        profile = SpaceProfile('d1',0,assignments=[Assignment('app',None,True),Assignment('app',1)])
        controller.profiles[('d1',0)] = profile
        controller.start()
        self.assertEqual(profile.assignments[1].window_id,1)
        self.assertEqual(profile.assignments[0].window_id,2)

    def pending_template(self, display='d1'):
        controller,backend = self.make(apps=[ApplicationRef('slow','Slow app')])
        backend.auto_launch = False
        controller.templates = [LayoutTemplate('template','Slow layout','1x1',assignments=[Assignment('slow',None,True)])]
        controller.restore_template('template',display,0)
        self.assertEqual(backend.launches,['slow'])
        return controller,backend

    def maximized_behind(self, count=3, order=(1,2,3), pointer=None):
        """Window 3 maximized from its own button, left behind the others."""
        controller,backend = self.make([record(h,f'app{h}') for h in range(1,count+1)])
        controller.start()
        tile = backend.windows[3].rect
        backend.z_order = list(order);backend.foreground_hwnd = order[0]
        backend.cursor = pointer or (tile.right-60,tile.y+15)
        backend.window_at = lambda point: 3
        backend.windows[3] = replace(backend.windows[3],state='maximized',rect=Rect(0,0,1920,1080))
        backend.operations.clear()
        return controller,backend,tile

    def fronted(self, backend):
        return [o for o in backend.operations if o[0] in ('activate','raise')]

    def test_window_maximized_by_its_own_button_comes_in_front_of_the_tiles(self):
        controller,backend,_ = self.maximized_behind()
        controller._handle_event({'type':'location','hwnd':3})
        self.assertEqual(backend.z_order[0],3);self.assertEqual(backend.foreground_hwnd,3)
        self.assertEqual(backend.windows[3].state,'maximized')
        # Once per maximization, and nothing more once in front.
        controller._handle_event({'type':'location','hwnd':3});controller._recheck_front()
        self.assertEqual(self.fronted(backend),[('activate',3)])
        # Restored, then maximized again behind: in front again.
        backend.windows[3] = replace(backend.windows[3],state='normal',rect=controller._tile_rects[3][1])
        controller._handle_event({'type':'location','hwnd':3})
        backend.windows[3] = replace(backend.windows[3],state='maximized',rect=Rect(0,0,1920,1080))
        backend.z_order = [1,2,3]
        controller._handle_event({'type':'location','hwnd':3})
        self.assertEqual(backend.z_order[0],3)

    def test_active_window_still_behind_is_raised_and_not_left_always_on_top(self):
        controller,backend,_ = self.maximized_behind()
        backend._to_front = lambda hwnd: None  # Activated, not raised.
        controller._handle_event({'type':'location','hwnd':3})
        self.assertEqual(backend.foreground_hwnd,3);self.assertEqual(backend.z_order[0],1)
        del backend._to_front
        controller._recheck_front()
        self.assertEqual(backend.z_order[0],3)
        backend.topmost.add(3)
        controller._recheck_topmost()
        self.assertEqual(backend.topmost,set())
        controller._recheck_topmost()
        self.assertIsNone(controller._topmost_check)
        # A window that never answers is not asked forever.
        backend.topmost.add(3);backend.drop_topmost = lambda hwnd: False
        controller._topmost_check = (3,0,2)
        controller._recheck_topmost();self.assertIsNotNone(controller._topmost_check)
        controller._recheck_topmost();self.assertIsNone(controller._topmost_check)

    def test_window_refused_the_foreground_never_covers_the_keyboard(self):
        controller,backend,_ = self.maximized_behind()
        backend.failures.add(3)  # Windows refuses the activation.
        controller._handle_event({'type':'location','hwnd':3})
        for _ in range(3): controller._recheck_front()
        self.assertEqual(self.fronted(backend),[('activate',3)]*4)
        self.assertEqual(backend.z_order[0],1);self.assertIsNone(controller._raise_check)

    def test_activation_is_not_asked_again_once_the_pointer_is_on_a_tile(self):
        controller,backend,_ = self.maximized_behind()
        backend.failures.add(3)
        controller._handle_event({'type':'location','hwnd':3})
        backend.window_at = lambda point: 1
        for _ in range(3): controller._recheck_front()
        # The click, and one more try at once.
        self.assertEqual(self.fronted(backend),[('activate',3)]*2)

    def test_activation_refused_once_is_asked_again(self):
        controller,backend,_ = self.maximized_behind()
        backend.failures.add(3)
        controller._handle_event({'type':'location','hwnd':3})
        backend.failures.clear()
        controller._recheck_front()
        self.assertEqual(backend.z_order[0],3);self.assertEqual(backend.foreground_hwnd,3)
        # Then the user goes back to the other window: left there.
        backend.foreground_hwnd = 1;backend.z_order = [1,3,2]
        controller._recheck_front()
        self.assertEqual(backend.foreground_hwnd,1);self.assertIsNone(controller._raise_check)

    def test_window_maximized_by_a_drag_is_not_brought_to_the_front_later(self):
        controller,backend,_ = self.maximized_behind()
        controller._interacting.add(3)
        controller._enqueue_event({'type':'location','hwnd':3})
        controller._handle_event({'type':'location','hwnd':3})
        controller._interacting.clear()
        controller._handle_event({'type':'location','hwnd':3})
        controller.refresh()
        self.assertEqual(self.fronted(backend),[])
        # Maximized before SmartGrid saw it at all: not either.
        other,backend,_ = self.maximized_behind()
        other._maximized.clear();other.windows=[w for w in other.windows if w.ref.hwnd!=3]
        other.refresh(auto=False)
        self.assertTrue(other._maximized[3]["handled"])

    def test_maximized_window_comes_to_the_front_from_the_event_thread(self):
        controller,backend,_ = self.maximized_behind()
        controller._enqueue_event({'type':'location','hwnd':3})
        self.assertEqual(backend.z_order[0],3)
        controller._handle_event({'type':'location','hwnd':3})
        self.assertEqual(self.fronted(backend),[('activate',3)])

    def busy_enqueue(self, controller, hwnd):
        """The event queued while the runtime holds the lock."""
        import threading
        with controller._lock:
            thread = threading.Thread(target=controller._enqueue_event,args=({'type':'location','hwnd':hwnd},))
            thread.start();thread.join()

    def test_pointer_gone_before_the_event_is_handled_is_no_miss(self):
        controller,backend,_ = self.maximized_behind()
        self.busy_enqueue(controller,3)
        backend.cursor = (5,5);backend.window_at = lambda point: 1
        controller._handle_event({'type':'location','hwnd':3})
        self.assertEqual(backend.z_order[0],3)

    def test_active_window_is_raised_at_once_whatever_the_pointer_does_next(self):
        controller,backend,_ = self.maximized_behind()
        backend.foreground_hwnd = 3
        controller._handle_event({'type':'location','hwnd':3})
        self.assertEqual(self.fronted(backend),[('raise',3)])
        # Sent behind again by its application: raised at the next checks,
        # three times at most.
        backend.cursor = (5,5)
        for _ in range(3):
            backend.z_order = [1,2,3];controller._recheck_front()
            self.assertEqual(backend.z_order[0],3)
        self.assertIsNone(controller._raise_check)

    def test_foreground_taken_back_after_its_activation_is_respected(self):
        controller,backend,_ = self.maximized_behind()
        controller._handle_event({'type':'location','hwnd':3})
        backend.foreground_hwnd = 1;backend.z_order = [1,3,2]
        controller._recheck_front()
        self.assertEqual(self.fronted(backend),[('activate',3)]);self.assertIsNone(controller._raise_check)

    def test_late_activation_is_followed_by_a_raise(self):
        controller,backend,_ = self.maximized_behind()
        backend.failures.add(3)
        controller._handle_event({'type':'location','hwnd':3})
        controller._recheck_front()
        backend.foreground_hwnd = 3
        controller._recheck_front()
        self.assertEqual(backend.z_order[0],3)

    def test_another_window_activated_before_the_event_is_handled_stays_in_front(self):
        controller,backend,_ = self.maximized_behind()
        self.busy_enqueue(controller,3)
        backend.foreground_hwnd = 2
        controller._handle_event({'type':'location','hwnd':3})
        self.assertEqual(self.fronted(backend),[]);self.assertIsNone(controller._raise_check)

    def test_restored_and_maximized_again_before_being_handled(self):
        controller,backend,tile = self.maximized_behind()
        controller._handle_event({'type':'location','hwnd':3})
        maximized = backend.windows[3]
        backend.windows[3] = replace(maximized,state='normal',rect=tile)
        controller._enqueue_event({'type':'location','hwnd':3})
        backend.windows[3] = maximized;backend.z_order = [1,2,3];backend.foreground_hwnd = 1
        controller._enqueue_event({'type':'location','hwnd':3})
        controller._handle_event({'type':'location','hwnd':3})
        self.assertEqual(backend.z_order[0],3)

    def test_maximized_while_another_window_is_held_comes_to_the_front_after(self):
        controller,backend,_ = self.maximized_behind()
        controller._interacting.add(1)
        controller._handle_event({'type':'location','hwnd':3})
        self.assertEqual(self.fronted(backend),[])
        controller._interacting.clear();controller.refresh()
        self.assertEqual(backend.z_order[0],3)

    def test_card_of_a_window_minimized_while_maximized_brings_it_to_the_front(self):
        controller,backend,_ = self.maximized_behind(order=(3,1,2))
        next(a for a in controller.profile('d1',0).assignments if a and a.window_id==3).pinned = True
        controller.refresh()
        backend.windows[3] = replace(backend.windows[3],state='minimized')
        controller.refresh()
        backend.z_order = [1,2,3];backend.foreground_hwnd = 1
        # Windows brings it back as it was before: maximized.
        backend.show = lambda hwnd: backend.windows.update({hwnd:replace(backend.windows[hwnd],state='maximized')}) or False
        index = next(i for i,a in enumerate(controller.profile('d1',0).assignments) if a and a.window_id==3)
        backend.operations.clear()
        controller.activate_reserved('d1',0,index)
        self.assertEqual(backend.windows[3].state,'maximized')
        self.assertEqual(backend.z_order[0],3);self.assertEqual(backend.foreground_hwnd,3)
        controller._handle_event({'type':'location','hwnd':3})
        # Recalled in front by the backend itself: not shown without activation.
        shown = []
        backend.windows[3] = replace(backend.windows[3],state='minimized');controller.refresh()
        backend.show = shown.append
        backend.recall_maximized = lambda hwnd: backend.windows.update({hwnd:replace(backend.windows[hwnd],state='maximized')}) or True
        backend.foreground_hwnd = 3
        controller.activate_reserved('d1',0,index)
        self.assertEqual(shown,[]);self.assertEqual(backend.windows[3].state,'maximized')
        backend.operations[:] = backend.operations[:1]
        controller._enqueue_event({'type':'location','hwnd':3})
        controller._handle_event({'type':'location','hwnd':3})
        for _ in range(3): controller._recheck_front() if controller._raise_check else None
        self.assertEqual(self.fronted(backend),[('activate',3)])

    def test_card_of_a_window_back_in_its_tile_gives_it_no_focus(self):
        controller,backend,_ = self.maximized_behind(order=(3,1,2))
        next(a for a in controller.profile('d1',0).assignments if a and a.window_id==3).pinned = True
        controller.refresh()
        backend.windows[3] = replace(backend.windows[3],state='minimized')
        controller.refresh()
        index = next(i for i,a in enumerate(controller.profile('d1',0).assignments) if a and a.window_id==3)
        backend.foreground_hwnd = 1;backend.operations.clear()
        controller.activate_reserved('d1',0,index)
        self.assertEqual(backend.windows[3].state,'normal')
        self.assertEqual(self.fronted(backend),[]);self.assertEqual(backend.foreground_hwnd,1)

    def spaces(self, shared=False, windows=(1,2,3)):
        """Windows 1 to 3 in space 1, 3 maximized in front of them; left for
        space 2, where window 1 is too when shared."""
        controller,backend = self.make([record(h,f'app{h}') for h in windows])
        controller.start()
        if shared:
            controller.profiles[('d1',1)] = SpaceProfile('d1',1,assignments=[Assignment('app1',1)])
        backend.windows[3] = replace(backend.windows[3],state='maximized')
        backend.restore_maximized.add(3);backend.foreground_hwnd = 3;backend.z_order = [3,1,2]
        controller.refresh()
        controller.switch_space('d1',1)
        self.assertEqual(backend.windows[3].state,'minimized')
        backend.z_order = [1,2,3];backend.foreground_hwnd = 0
        backend.operations.clear()
        return controller,backend

    def test_window_maximized_in_a_space_comes_back_in_front_of_its_tiles(self):
        controller,backend = self.spaces()
        controller.switch_space('d1',0)
        self.assertEqual(backend.windows[3].state,'maximized')
        self.assertEqual(backend.foreground_hwnd,3);self.assertEqual(backend.z_order[0],3)
        shown = [o for o in backend.operations if o[0] in ('show','recall')]
        self.assertEqual(shown[-1],('recall',3));self.assertEqual({o[1] for o in shown},{1,2,3})

    def test_window_shared_by_both_spaces_and_not_in_use_does_not_cover_it(self):
        controller,backend = self.spaces(shared=True)
        controller.switch_space('d1',0)
        self.assertEqual(backend.foreground_hwnd,3);self.assertEqual(backend.z_order[0],3)

    def test_window_in_use_in_both_spaces_keeps_the_keyboard_and_the_front(self):
        controller,backend = self.spaces(shared=True)
        backend.foreground_hwnd = 1
        controller.switch_space('d1',0)
        self.assertEqual(backend.foreground_hwnd,1);self.assertEqual(self.fronted(backend),[])
        self.assertNotIn(('recall',3),backend.operations)

    def test_floating_or_unknown_window_in_use_is_not_covered_by_a_space_switch(self):
        for hwnd in (8,77):
            controller,backend = self.spaces()
            if hwnd == 8:
                backend.windows[8] = record(8,'note');controller._floating.add(8)
            backend.foreground_hwnd = hwnd
            controller.switch_space('d1',0)
            self.assertEqual(backend.foreground_hwnd,hwnd);self.assertEqual(self.fronted(backend),[])
            self.assertNotIn(('recall',3),backend.operations)
            controller.stop()

    def test_space_switched_from_a_window_of_the_space_left_or_the_tray_menu(self):
        for shell in (False,True):
            controller,backend = self.spaces()
            backend.windows[4] = record(4,'app4');controller.refresh()
            self.assertTrue(controller._is_tiled(4))
            backend.foreground_hwnd = 66 if shell else 4
            backend.is_shell_surface = lambda hwnd: hwnd == 66
            controller.switch_space('d1',0)
            self.assertEqual(backend.foreground_hwnd,3);self.assertEqual(backend.z_order[0],3)
            controller.stop()

    def test_space_left_with_a_tile_in_front_of_the_maximized_window(self):
        controller,backend = self.spaces()
        controller._space_front[('d1',0)] = 1
        controller.switch_space('d1',0)
        self.assertNotIn(('recall',3),backend.operations);self.assertEqual(self.fronted(backend),[])
        self.assertEqual([o[1] for o in backend.operations if o[0]=='show'][-1],1)

    def test_space_shown_from_another_display_does_not_take_the_keyboard(self):
        controller,backend = self.spaces()
        backend.windows[9] = record(9,'other','d2');backend.foreground_hwnd = 9
        controller.switch_space('d1',0)
        self.assertEqual(backend.foreground_hwnd,9)
        self.assertEqual(self.fronted(backend),[('raise',3)]);self.assertEqual(backend.z_order[0],3)

    def test_of_two_maximized_windows_the_one_in_front_comes_back_in_front(self):
        for front in (2,3):
            controller,backend = self.make([record(h,f'app{h}') for h in (1,2,3)])
            controller.start()
            for h in (2,3):
                backend.windows[h] = replace(backend.windows[h],state='maximized');backend.restore_maximized.add(h)
            backend.foreground_hwnd = front;controller.refresh()
            controller.switch_space('d1',1);backend.foreground_hwnd = 0
            controller.switch_space('d1',0)
            self.assertEqual(backend.foreground_hwnd,front)
            controller.stop()

    def test_space_without_a_maximized_window_gives_no_focus(self):
        controller,backend = self.make([record(h,f'app{h}') for h in (1,2)])
        controller.start();controller.switch_space('d1',1)
        backend.foreground_hwnd = 0;backend.operations.clear()
        controller.switch_space('d1',0)
        self.assertEqual(backend.foreground_hwnd,0);self.assertEqual(self.fronted(backend),[])

    def test_maximization_first_seen_by_a_rescan_comes_to_the_front_too(self):
        controller,backend,_ = self.maximized_behind()
        controller.refresh()
        self.assertEqual(self.fronted(backend),[('activate',3)])
        controller._handle_event({'type':'location','hwnd':3})
        self.assertEqual(self.fronted(backend),[('activate',3)])

    def test_window_already_in_front_once_maximized_is_left_alone(self):
        controller,backend,_ = self.maximized_behind(order=(3,1,2))
        controller._handle_event({'type':'location','hwnd':3})
        controller._recheck_front()
        self.assertEqual(self.fronted(backend),[])

    def test_window_maximizing_itself_in_the_background_stays_behind(self):
        controller,backend,tile = self.maximized_behind(pointer=(5,5))
        controller._handle_event({'type':'location','hwnd':3})
        self.assertEqual(self.fronted(backend),[])
        # The pointer on its content, or on another window in front of it.
        for pointer,over in (((tile.right-60,tile.y+200),3),((tile.right-60,tile.y+15),1)):
            controller._maximized.clear();backend.cursor = pointer
            backend.window_at = lambda point: over
            controller._handle_event({'type':'location','hwnd':3})
        self.assertEqual(self.fronted(backend),[]);self.assertIsNone(controller._raise_check)

    def test_another_window_activated_meanwhile_is_not_covered(self):
        controller,backend,_ = self.maximized_behind()
        backend.failures.add(3)
        controller._handle_event({'type':'location','hwnd':3})
        backend.foreground_hwnd = 2
        controller._recheck_front()
        self.assertEqual(self.fronted(backend),[('activate',3)])

    def test_floating_windows_and_a_stopped_grid_are_never_brought_to_the_front(self):
        controller,backend,_ = self.maximized_behind()
        controller._floating.add(3)
        controller._handle_event({'type':'location','hwnd':3})
        controller._floating.clear();controller._maximized.clear();controller.paused = True
        controller._handle_event({'type':'location','hwnd':3})
        self.assertEqual(self.fronted(backend),[])
        # A floating window in front of it stays there on its own.
        controller,backend,_ = self.maximized_behind(order=(1,3,2))
        controller._floating.add(1)
        controller._handle_event({'type':'location','hwnd':3})
        self.assertEqual(self.fronted(backend),[])

    def test_launched_application_starting_maximized_goes_into_its_tile(self):
        controller,backend = self.pending_template()
        arrived = backend.add_window('slow',state='maximized');hwnd = arrived.ref.hwnd
        controller.refresh()
        self.assertEqual(controller.profile('d1',0).assignments[0].window_id,hwnd)
        self.assertEqual(backend.windows[hwnd].state,'normal')
        self.assertEqual(controller._tile_rects[hwnd][1],backend.windows[hwnd].rect)
        self.assertNotEqual(backend.windows[hwnd].rect,arrived.rect)

    def test_launched_application_maximizing_itself_is_restored_three_more_times(self):
        controller,backend = self.pending_template()
        hwnd = backend.add_window('slow').ref.hwnd
        controller.refresh()
        for _ in range(3):
            backend.maximize(hwnd);controller.refresh()
            self.assertEqual(backend.windows[hwnd].state,'normal')
            self.assertEqual(controller._tile_rects[hwnd][1],backend.windows[hwnd].rect)
        backend.maximize(hwnd);controller.refresh()
        self.assertEqual(backend.windows[hwnd].state,'maximized')

    def test_maximize_after_the_launch_grace_is_kept(self):
        controller,backend = self.pending_template()
        hwnd = backend.add_window('slow').ref.hwnd
        controller.refresh()
        controller._launch_grace[hwnd][0] -= 6
        backend.maximize(hwnd);controller.refresh()
        self.assertEqual(backend.windows[hwnd].state,'maximized')
        self.assertFalse(controller._launch_grace)

    def test_launched_application_maximized_by_hand_during_the_grace_is_kept(self):
        controller,backend = self.pending_template()
        hwnd = backend.add_window('slow').ref.hwnd
        controller.refresh()
        tile = controller._tile_rects[hwnd][1]
        backend.cursor = (tile.right-60,tile.y+15)
        backend.window_at = lambda point: hwnd
        backend.maximize(hwnd);controller.refresh()
        self.assertEqual(backend.windows[hwnd].state,'maximized')
        self.assertNotIn(hwnd,controller._launch_grace)

    def test_launched_application_maximized_from_the_palette_during_the_grace_is_kept(self):
        controller,backend = self.pending_template()
        window = backend.add_window('slow');hwnd = window.ref.hwnd
        controller.refresh()
        self.assertTrue(controller.window_action('maximize',window.ref))
        self.assertEqual(backend.windows[hwnd].state,'maximized')
        self.assertNotIn(hwnd,controller._launch_grace)

    def test_maximized_launch_is_kept_while_paused_floating_or_not_launched(self):
        controller,backend = self.pending_template()
        other = backend.add_window('other',state='maximized').ref.hwnd
        controller.refresh()
        self.assertEqual(backend.windows[other].state,'maximized')
        backend.remove_window(other);controller.refresh()
        hwnd = backend.add_window('slow').ref.hwnd
        controller.refresh()
        controller.pause()
        backend.maximize(hwnd);controller.refresh()
        self.assertEqual(backend.windows[hwnd].state,'maximized')
        controller.paused = False;controller._floating.add(hwnd)
        controller.refresh()
        self.assertEqual(backend.windows[hwnd].state,'maximized')

    def test_late_application_arrives_on_target_secondary_display(self):
        controller,backend = self.pending_template('d2')
        arrived = backend.add_window('slow')
        controller.refresh(auto=False)
        assignment = controller.profile('d2',0).assignments[0]
        self.assertEqual(assignment.window_id,arrived.ref.hwnd)
        self.assertEqual(backend.windows[arrived.ref.hwnd].display_id,'d2')
        self.assertEqual(backend.windows[arrived.ref.hwnd].rect,controller.resolved_rects('d2',0)[0])

    def test_pause_does_not_minimize_late_active_context_application(self):
        controller,backend = self.pending_template()
        controller.pause()
        arrived = backend.add_window('slow')
        original = deepcopy(arrived)
        controller.refresh(auto=False)
        self.assertEqual(backend.windows[arrived.ref.hwnd].state,'normal')
        self.assertEqual(backend.windows[arrived.ref.hwnd].rect,original.rect)
        controller.resume()
        self.assertEqual(backend.windows[arrived.ref.hwnd].rect,controller.resolved_rects('d1',0)[0])

    def test_late_application_after_clear_cannot_repopulate_context(self):
        controller,backend = self.pending_template()
        controller.clear_space('d1',0)
        controller.apply_drafts()
        arrived = backend.add_window('slow')
        before=deepcopy(arrived.rect)
        controller.refresh(auto=True)
        self.assertEqual(backend.windows[arrived.ref.hwnd].rect,before)
        self.assertTrue(all(a is None for a in controller.profile('d1',0).assignments))
        self.assertEqual(backend.windows[arrived.ref.hwnd].state,'normal')

    def test_failed_geometry_edit_preserves_previous_draft(self):
        controller,backend = self.make([record(1),record(2)])
        draft = controller.draft('d1',0)
        draft.profile.preset = '2x1'
        draft.profile.assignments = [Assignment('app',1),Assignment('app',2)]
        draft.dirty = True
        previous = deepcopy(draft)
        with self.assertRaises(ValueError):
            controller.set_draft_geometry('d1',0,[Tile('only',0,0,1,1)])
        self.assertEqual(controller.draft('d1',0),previous)

    def test_stop_leaves_parked_windows_minimized_and_tiles_in_place(self):
        controller,backend = self.make([record(1),record(2,state='minimized'),record(3)])
        controller.start()
        controller.profiles[('d1',1)] = SpaceProfile('d1',1,assignments=[Assignment('app',3)])
        controller.switch_space('d1',1)
        self.assertEqual((backend.windows[1].state,backend.windows[2].state),('minimized','minimized'))
        controller.pause()
        before = deepcopy(backend.windows);parked = set(controller._parked);originals = dict(controller._originals)
        backend.operations.clear()
        controller.stop()
        self.assertEqual(backend.windows,before)
        self.assertEqual(backend.operations,[])
        self.assertEqual((controller._parked,controller._originals),(parked,originals))
        self.assertIn(1,parked)

    def test_malformed_archive_is_atomic_without_desktop_actions(self):
        controller,backend = self.make([record(1)])
        controller.templates = [LayoutTemplate('existing','Existing')]
        controller.profile('d1',0).assignments = [Assignment('app',1)]
        previous_templates = deepcopy(controller.templates)
        previous_profiles = deepcopy(controller.profiles)
        path = Path(self.temporary.name)/'invalid-archive.json'
        path.write_text(json.dumps({'format':'smartgrid-layouts','version':1,
            'templates':[asdict(LayoutTemplate('valid','Valid')),{'id':'bad','name':'Bad','preset':'custom','tiles':[]}]}))
        with self.assertRaises(ValueError):
            controller.import_archive(path)
        self.assertEqual(controller.templates,previous_templates)
        self.assertEqual(controller.profiles,previous_profiles)
        self.assertEqual(backend.operations,[])
        self.assertEqual(backend.launches,[])

    def test_wrong_layout_container_recovers_without_crashing_startup(self):
        path = Path(self.temporary.name)/'layouts.json'
        path.write_text(json.dumps({'version':1,'templates':None,'profiles':[]}))
        repository = Repository(self.temporary.name)
        templates,profiles = repository.load_layouts()
        self.assertEqual(templates,[])
        self.assertEqual(profiles,{})
        self.assertTrue(repository.errors)


    def test_undo_after_close_does_not_reinject_dead_window_references(self):
        controller,backend = self.make([record(1),record(2)])
        controller.start()
        # Out of its tile: Arrange has something to put back, and to undo.
        backend.windows[2]=replace(backend.windows[2],rect=Rect(5,5,300,300))
        controller.arrange('d1')
        backend.remove_window(1)
        controller.refresh(auto=False)
        controller.undo()
        refs = {a.window_id for profile in controller.profiles.values()
                for a in profile.assignments if a and a.window_id}
        self.assertNotIn(1,refs)
        self.assertIn(2,refs)

    def test_stop_asks_nothing_of_a_window_that_refuses_placement(self):
        original = record(1)
        controller,backend = self.make([original])
        controller.start()
        tiled = backend.windows[1].rect
        backend.failures.add(1);backend.operations.clear()
        controller.stop();controller.stop()
        self.assertEqual(backend.operations,[])
        self.assertEqual(backend.windows[1].rect,tiled);self.assertNotEqual(tiled,original.rect)
        # Its state from before tiling is kept for floating it later.
        self.assertEqual(controller._originals[1][1]['rect'],[original.rect.x,original.rect.y,original.rect.width,original.rect.height])

    def test_import_strips_runtime_handles_from_foreign_archive(self):
        controller,backend = self.make([record(1)])
        foreign = LayoutTemplate('foreign','Foreign','1x1',assignments=[Assignment('app',1)])
        path = Path(self.temporary.name)/'foreign.json'
        path.write_text(json.dumps({'format':'smartgrid-layouts','version':1,'templates':[asdict(foreign)]}))
        controller.import_archive(path)
        self.assertIsNone(controller.templates[-1].assignments[0].window_id)
        self.assertEqual(backend.operations,[])

    def test_explicit_and_custom_overflow_survive_storage_without_losing_geometry(self):
        from smartgrid.core.models import Tile
        for preset,tiles in [('2x2',[]),('custom',[Tile('one',0,0,1,1)])]:
            with self.subTest(preset=preset):
                controller,backend=self.make([record(i,app=f'app{i}') for i in range(1,31)])
                controller.profiles[('d1',0)]=SpaceProfile('d1',0,preset=preset,tiles=tiles)
                controller.start()
                profile=controller.profile('d1',0)
                self.assertEqual(len(profile.assignments),30)
                self.assertEqual(profile.preset,preset)
                self.assertEqual(profile.tiles,tiles)
                self.assertEqual(len(controller.last_result.placed),30)
                reloaded=Controller(backend,Repository(self.temporary.name))
                self.assertEqual(reloaded.profile('d1',0).tiles,tiles)
                self.assertEqual(len(reloaded.profile('d1',0).assignments),30)
                self.assertFalse(reloaded.repository.errors)

    def test_persisted_invalid_settings_retained_before_next_save(self):
        from smartgrid.core.models import Settings
        path=Path(self.temporary.name)/'settings.json'
        original='{"version":1,"settings":{"gap":-7}}'
        path.write_text(original)
        repository=Repository(self.temporary.name)
        repository.load_settings()
        repository.save_settings(Settings())
        backups=list(path.parent.glob('settings.json.*.invalid'))
        self.assertEqual(len(backups),1)
        self.assertEqual(backups[0].read_text(),original)

    def test_applying_named_context_does_not_commit_other_dirty_context(self):
        controller,backend=self.make([record(1)])
        controller.set_assignment('d1',0,0,Assignment('app',1))
        controller.set_assignment('d1',1,0,Assignment('later',None,True))
        controller.apply_drafts(contexts=[('d1',0)])
        self.assertTrue(controller.draft('d1',1).dirty)
        self.assertFalse(controller.profile('d1',1).assignments)

    def test_floating_pin_keeps_reference_and_restores_without_launching_duplicate(self):
        controller,backend=self.make([record(1)])
        controller.profiles[('d1',0)]=SpaceProfile('d1',0,assignments=[Assignment('app',1,True)])
        controller.start()
        controller.toggle_float(1)
        self.assertEqual(controller.profile('d1',0).assignments[0].window_id,1)
        self.assertIn(1,controller._floating)
        controller.refresh(auto=False)
        self.assertTrue(controller.windows[0].floating)
        self.assertEqual(controller.reserved_slots()[0]['state'],'FLOATING')
        controller.activate_reserved('d1',0,0)
        self.assertNotIn(1,controller._floating)
        self.assertFalse(backend.launches)
        self.assertEqual(backend.windows[1].rect,controller.resolved_rects('d1',0)[0])

    def test_cancelled_native_interaction_clears_preview_without_changing_membership(self):
        controller,backend=self.make([record(1)])
        controller.start()
        original=deepcopy(controller.profile('d1',0))
        controller._handle_event({'type':'move_start','hwnd':1})
        controller.preview_rectangles=[('d1',Rect(10,10,50,50))]
        controller._handle_event({'type':'move_end','hwnd':1})
        self.assertEqual(controller.preview_rectangles,[])
        self.assertEqual(controller.profile('d1',0),original)

    def test_read_only_diagnostic_does_not_backup_invalid_config(self):
        path=Path(self.temporary.name)/'settings.json'
        path.write_text('{"settings":{"gap":-2}}')
        repository=Repository(self.temporary.name,read_only=True)
        repository.load_settings()
        self.assertFalse(list(path.parent.glob('*.invalid')))
        self.assertEqual(path.read_text(),'{"settings":{"gap":-2}}')

    def test_undo_clear_restores_delayed_launch_destination(self):
        controller,backend=self.pending_template()
        controller.clear_space('d1',0)
        controller.apply_drafts()
        controller.undo()
        arrived=backend.add_window('slow')
        controller.refresh(auto=True)
        self.assertEqual(controller.profile('d1',0).assignments[0].window_id,arrived.ref.hwnd)
        self.assertNotIn(arrived.ref.hwnd,controller._floating)

    def test_template_preserves_native_resized_geometry(self):
        controller,backend=self.make([record(1)])
        profile=SpaceProfile('d1',0,preset='2x1',assignments=[Assignment('app',1)],
            resize_tiles=[Tile('left',0,0,.7,1),Tile('right',.7,0,.3,1)])
        template=controller.save_profile_template('Resized',profile)
        self.assertEqual(template.preset,'custom')
        self.assertEqual(template.tiles,profile.resize_tiles)
        self.assertIsNone(template.assignments[0].window_id)

    def test_template_of_a_space_holding_more_windows_than_its_tiles_is_the_grid_shown(self):
        controller,backend=self.make([record(1)])
        tiles=[Tile(f't{i}',(i%4)/4,(i//4)/4,.25,.25) for i in range(16)]
        profile=SpaceProfile('d1',0,preset='custom',tiles=tiles,
            assignments=[Assignment(f'app{i}',None,i<15) for i in range(21)]+[None]*4)
        template=controller.save_profile_template('All25',profile)
        self.assertEqual((template.preset,template.tiles),('5x5',[]))
        self.assertEqual([a.app_id for a in template.assignments if a],[f'app{i}' for i in range(21)])
        self.assertEqual(sum(a.pinned for a in template.assignments if a),15)
        fitting=SpaceProfile('d1',0,preset='custom',tiles=tiles,assignments=[Assignment('app')]+[None]*20)
        self.assertEqual(controller.save_profile_template('Fits',fitting).preset,'custom')

    def test_activation_tiles_maximized_windows_and_other_open_apps(self):
        controller,backend=self.make([record(1,state='maximized'),record(2,app='other')])
        original=deepcopy(backend.windows)
        controller.start()
        self.assertCountEqual(controller.last_result.placed,[1,2])
        self.assertEqual(backend.windows[1].state,'normal')
        self.assertEqual(len(controller.profile('d1',0).assignments),2)
        tiled=backend.windows[1].rect
        controller.stop()
        self.assertEqual(backend.windows[1].state,'normal')
        self.assertEqual(backend.windows[1].rect,tiled);self.assertNotEqual(tiled,original[1].rect)

    def test_explicit_arrange_restores_maximized_app_but_automatic_reflow_preserves_it(self):
        from dataclasses import replace
        controller,backend=self.make([record(1),record(2,app='other')])
        controller.start()
        backend.windows[1]=replace(backend.windows[1],state='maximized')
        operations=len(backend.operations)
        controller.refresh(auto=True)
        self.assertEqual(backend.windows[1].state,'maximized')
        self.assertFalse(any(o[0]=='place' for o in backend.operations[operations:]))
        controller.arrange('d1')
        self.assertCountEqual(controller.last_result.placed,[1,2])
        self.assertEqual(backend.windows[1].state,'normal')

    def test_unchanged_periodic_discovery_does_not_rebuild_ui(self):
        controller,backend=self.make([record(1)])
        notifications=[]
        controller.subscribe(lambda:notifications.append(True))
        for _ in range(20):
            controller.refresh(auto=False)
        self.assertFalse(notifications)
        backend.windows[1].title='Changed title'
        controller.refresh(auto=False)
        self.assertEqual(len(notifications),1)

    def test_applying_unchanged_empty_draft_does_not_pretend_tiling_is_active(self):
        controller,backend=self.make([record(1)])
        controller.draft('d1',0)
        controller.apply_drafts()
        self.assertFalse(controller.running)
        self.assertFalse(backend.operations)
        self.assertIn('Turn Tiling on',controller.status)


class RestartBindingTests(unittest.TestCase):
    def test_restart_forgets_closed_regular_apps_but_keeps_pins_and_rebinds_open_windows(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','Display',Rect(0,0,1920,1080),primary=True)
            apps=[ApplicationRef(name,name) for name in ('open','closed','pinned')]
            repository=Repository(directory)
            repository.save_layouts([],{('d1',0):SpaceProfile('d1',0,assignments=[
                Assignment('closed'),Assignment('open'),Assignment('pinned',None,True)])})
            backend=FakeBackend([display],[record(1,'open')],apps)
            controller=Controller(backend,Repository(directory))
            assignments=controller.profile('d1',0).assignments
            self.assertEqual([(a.app_id,a.window_id,a.pinned) for a in assignments if a],
                             [('open',1,False),('pinned',None,True)])


class RestartIdentityTests(unittest.TestCase):
    def make(self, directory, pins=(False,False), displays=1):
        shown=[Display(f'd{i+1}',f'D{i+1}',Rect(1920*i,0,1920,1080),primary=not i) for i in range(displays)]
        backend=FakeBackend(shown,[record(1,'chrome'),record(2,'chrome')],[ApplicationRef('chrome','Chrome')])
        backend.auto_launch=False
        controller=Controller(backend,Repository(directory))
        controller.profiles[('d1',0)]=SpaceProfile('d1',0,assignments=[
            Assignment('chrome',2,pins[0]),Assignment('chrome',1,pins[1])])
        controller.start()
        return backend,controller

    def restart(self, backend, directory, start=True):
        controller=Controller(backend,Repository(directory))
        if start: controller.start()
        return controller

    def tiles(self, controller, space=0):
        return [(a.window_id,a.pinned) if a else None for a in controller.profile('d1',space).assignments]

    def test_windows_that_stayed_open_return_to_their_tiles(self):
        for pins in ((False,False),(True,True),(True,False),(False,True)):
            # Quit, or ended without a goodbye.
            for crash in (False,True):
                with self.subTest(pins=pins,crash=crash),tempfile.TemporaryDirectory() as directory:
                    backend,controller=self.make(directory,pins)
                    if not crash: controller.quit()
                    self.assertEqual(self.tiles(self.restart(backend,directory)),[(2,pins[0]),(1,pins[1])])

    def test_a_restart_without_start_forgets_nothing(self):
        for quits in (False,True):
            with self.subTest(quits=quits),tempfile.TemporaryDirectory() as directory:
                backend,controller=self.make(directory);controller.quit()
                for _ in range(2):
                    idle=self.restart(backend,directory,start=False)
                    self.assertEqual(self.tiles(idle),[(2,False),(1,False)])
                    if quits: idle.quit()
                self.assertEqual(self.tiles(self.restart(backend,directory)),[(2,False),(1,False)])

    def test_the_session_is_not_emptied_before_the_windows_are_found(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory);controller.quit()
            before=(Path(directory)/'session.json').read_text()
            bind=Controller._bind_restored_profiles
            try:
                def crash(*args): raise RuntimeError('crash')
                Controller._bind_restored_profiles=crash
                with self.assertRaises(RuntimeError): Controller(backend,Repository(directory))
            finally: Controller._bind_restored_profiles=bind
            self.assertEqual((Path(directory)/'session.json').read_text(),before)
            self.assertEqual(self.tiles(self.restart(backend,directory)),[(2,False),(1,False)])

    def test_a_window_closed_meanwhile_does_not_move_the_other(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory,(True,True));controller.quit()
            backend.remove_window(2)
            self.assertEqual(self.tiles(self.restart(backend,directory)),[(None,True),(1,True)])

    def test_another_window_with_the_same_number_is_not_taken_for_it(self):
        for change in (dict(ref=WindowRef(2,77,'generation:2')),dict(ref=WindowRef(2,2,'other:2')),dict(app_id='note')):
            with self.subTest(change=change),tempfile.TemporaryDirectory() as directory:
                backend,controller=self.make(directory,(True,True));controller.quit()
                backend.windows[2]=replace(backend.windows[2],**change)
                restarted=Controller(backend,Repository(directory))
                self.assertFalse(restarted._parked)
                # The ordinary rule: window 1 keeps its own tile.
                self.assertEqual(self.tiles(restarted)[1],(1,True))
                self.assertIn(self.tiles(restarted)[0],[(None,True),(2,True)])
                self.assertEqual(self.tiles(restarted)[0][0],None if 'app_id' in change else 2)

    def test_windows_on_another_display_are_not_brought_back(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory,(True,True),displays=2);controller.quit()
            backend.windows[2]=replace(backend.windows[2],display_id='d2')
            self.assertEqual(self.tiles(self.restart(backend,directory)),[(None,True),(1,True)])
            self.assertEqual(backend.windows[2].display_id,'d2')

    def test_windows_of_a_hidden_space_stay_aside_through_a_restart(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory)
            controller.switch_space('d1',1)
            controller.profile('d1',1).assignments=[Assignment('chrome',1,True)]
            controller.arrange('d1')
            before=deepcopy(backend.windows);backend.operations.clear()
            controller.quit()
            # Quitting left every window as it was: no restoration.
            self.assertEqual(backend.windows,before);self.assertEqual(backend.operations,[])
            self.assertEqual((backend.windows[1].state,backend.windows[2].state),('normal','minimized'))
            restarted=self.restart(backend,directory,start=False)
            self.assertEqual((self.tiles(restarted),self.tiles(restarted,1)),([(2,False),(1,False)],[(1,True)]))
            # Minimized for its hidden space: parked again; the one shown in
            # the displayed space is not.
            self.assertEqual(restarted._parked,{2})
            restarted.start()
            self.assertEqual((backend.windows[1].state,backend.windows[2].state),('normal','minimized'))
            self.assertEqual(restarted._parked,{2})
            restarted.switch_space('d1',0)
            self.assertEqual({w.state for w in backend.windows.values()},{'normal'})
            self.assertEqual(self.tiles(restarted),[(2,False),(1,False)])
            restarted.quit()

    def test_no_title_is_stored_and_idle_scans_do_not_write(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory)
            backend.windows[1]=replace(backend.windows[1],title='Secret');controller.refresh()
            session=Path(directory)/'session.json'
            self.assertNotIn('Secret',session.read_text())
            self.assertEqual([e['hwnd'] for e in json.loads(session.read_text())['windows']],[2,1])
            session.unlink()
            for _ in range(20): controller.refresh()
            self.assertFalse(session.exists())

    def test_sessions_of_older_versions_and_invalid_entries_are_read(self):
        good=dict(display_id='d1',space=0,index=0,app_id='chrome',hwnd=2,pid=2,process='generation')
        for windows,kept in ((None,[]),('x',[]),([1,{},dict(good,hwnd='2'),dict(good,index=-1),dict(good,space=3),dict(good,process='')],[]),([good],[good])):
            with tempfile.TemporaryDirectory() as directory:
                data={'version':1,'pending':[],'active_spaces':{'d1':1}}
                if windows is not None: data['windows']=windows
                Repository(directory).save_session([],{})
                stored=json.loads((Path(directory)/'session.json').read_text())
                data['version']=stored['version']
                (Path(directory)/'session.json').write_text(json.dumps(data))
                session=Repository(directory).load_session()
                self.assertEqual((session['windows'],session['active_spaces']),(kept,{'d1':1}))

    def test_a_process_without_creation_date_is_not_recorded(self):
        self.assertEqual(Controller._process_key(WindowRef(1,42,'42:1337:5')),'42:1337')
        self.assertEqual(Controller._process_key(WindowRef(1,42,'42::5')),'')


class CollapsedResizeTests(unittest.TestCase):
    def test_collapsed_linked_resize_is_dropped_for_the_normal_layout(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','Display',Rect(0,0,2057,1059),primary=True)
            backend=FakeBackend([display],[record(1),record(2),record(3)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            profile=controller.profile('d1',0)
            # Logged on Windows: 147 px column, then a 3 px high tile.
            profile.resize_tiles=[Tile('0',0,0,.0773,1),Tile('1',.0773,0,.9227,.0102),Tile('2',.0773,.0102,.9227,.9898)]
            controller._reflow_all()
            self.assertEqual(profile.resize_tiles,[])
            heights=sorted(backend.windows[h].rect.height for h in (1,2,3))
            self.assertGreater(heights[0],400)


class GuideStateTests(unittest.TestCase):
    def test_swap_hints_and_space_event_follow_the_controller(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','Display',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1),record(2)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            self.assertIsNone(controller.swap_hints())
            backend.focused=1
            controller._swap_hwnd=1;controller._swap_snapshot=controller._snapshot()
            display_id,rect,arrows=controller.swap_hints()
            self.assertEqual((display_id,[(d,t) for d,t,x,y,_ in arrows]),('d1',[('right',1)]))
            controller._swap_snapshot=None
            controller.switch_space('d1',1)
            self.assertEqual(controller.space_event[:2],('d1',1))
            self.assertEqual(controller.status,'Space 2 · Display 1')


class TrayFocusTests(unittest.TestCase):
    def test_tray_menu_keeps_the_focused_window_outline(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','Display',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1),record(2)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            backend.foreground_hwnd=1;controller._update_border()
            self.assertEqual(controller._last_border,1)
            backend.foreground_hwnd=999;backend.is_shell_surface=lambda hwnd:hwnd==999
            controller._update_border()
            self.assertEqual(controller._last_border,1)


class PinnedStateTests(unittest.TestCase):
    def test_pinned_tile_states(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','Display',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1,'editor'),record(2,'other')],[ApplicationRef('closed','Closed')])
            controller=Controller(backend,Repository(directory));controller.start()
            profile=controller.profile('d1',0)
            profile.assignments=[Assignment('editor',1,True),Assignment('other',2),Assignment('closed',None,True)]
            backend.windows[1].state='minimized';controller.refresh(auto=False)
            states={s['app_id']:s['state'] for s in controller.reserved_slots()}
            self.assertEqual(states,{'editor':'MINIMIZED','closed':'CLOSED'})
            # Another window of the same app tiled in this space: no window for the pin.
            profile.assignments[2]=Assignment('other',None,True)
            self.assertEqual({s['app_id']:s['state'] for s in controller.reserved_slots()}['other'],'NO WINDOW')
            # The same app in another space of the display: OPEN ELSEWHERE.
            profile.assignments[1]=None
            controller.profile('d1',1).assignments=[Assignment('other',2)]
            self.assertEqual({s['app_id']:s['state'] for s in controller.reserved_slots()}['other'],'OPEN ELSEWHERE')


class HotkeyMigrationTests(unittest.TestCase):
    def test_retired_focus_shortcuts_are_replaced_but_custom_ones_kept(self):
        from smartgrid.core.models import Settings
        with tempfile.TemporaryDirectory() as directory:
            repository=Repository(directory)
            repository.save_settings(Settings(hotkeys={'focus_left':'Ctrl+Meta+Left','focus_up':'Ctrl+Shift+Up'}))
            controller=Controller(FakeBackend([Display('d1','D',Rect(0,0,1920,1080),primary=True)],[],[]),Repository(directory))
            self.assertEqual(controller.settings.hotkeys['focus_left'],'Ctrl+Alt+Left')
            self.assertEqual(controller.settings.hotkeys['focus_up'],'Ctrl+Shift+Up')
            self.assertEqual(Repository(directory).load_settings().hotkeys['focus_left'],'Ctrl+Alt+Left')

    def test_space_shortcuts_leave_altgr_to_azerty_keyboards(self):
        from smartgrid.core.models import Settings
        with tempfile.TemporaryDirectory() as directory:
            Repository(directory).save_settings(Settings(hotkeys={'space1':'Ctrl+Alt+1','space2':'Ctrl+Alt+2','space3':'Alt+3'}))
            controller=Controller(FakeBackend([Display('d1','D',Rect(0,0,1920,1080),primary=True)],[],[]),Repository(directory))
            self.assertEqual(controller.settings.hotkeys['space1'],'Ctrl+Alt+Shift+1')
            self.assertEqual(controller.settings.hotkeys['space2'],'Ctrl+Alt+Shift+2')
            self.assertEqual(controller.settings.hotkeys['space3'],'Alt+3')

    def test_a_saved_stop_shortcut_is_dropped(self):
        from smartgrid.core.controller import DEFAULT_HOTKEYS
        from smartgrid.core.models import Settings
        with tempfile.TemporaryDirectory() as directory:
            Repository(directory).save_settings(Settings(hotkeys={'stop':'Ctrl+Alt+Q','swap':'Ctrl+Alt+X'}))
            controller=Controller(FakeBackend([Display('d1','D',Rect(0,0,1920,1080),primary=True)],[],[]),Repository(directory))
            self.assertEqual(controller.settings.hotkeys,{'swap':'Ctrl+Alt+X'})
            self.assertNotIn('stop',DEFAULT_HOTKEYS | controller.settings.hotkeys)
            self.assertNotIn('stop',Repository(directory).load_settings().hotkeys)


class TilingOffTests(unittest.TestCase):
    """Turning tiling off, or quitting, leaves every window where it is."""
    def setUp(self):
        self.temporary=tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)

    def make(self, count=4):
        backend=FakeBackend([Display('d1','D',Rect(0,0,1920,1080),primary=True)],
                            [record(h,f'app{h}') for h in range(1,count+1)],[])
        controller=Controller(backend,Repository(self.temporary.name))
        controller.start()
        return controller,backend

    def spaces(self):
        """Windows 1 and 2 shown in space 2; 3 parked with space 1; 4 floating."""
        controller,backend=self.make()
        backend.foreground_hwnd=4;controller.toggle_float(4)
        controller.profiles[('d1',1)]=SpaceProfile('d1',1,assignments=[Assignment('app1',1),Assignment('app2',2)])
        controller.switch_space('d1',1)
        self.assertEqual((controller._parked,controller._floating),({3},{4}))
        return controller,backend

    def test_toggle_off_leaves_geometry_and_keeps_what_is_known(self):
        controller,backend=self.spaces()
        controller._hidden_by_template.add(77);controller._manual_minimized.add(78)
        before=deepcopy(backend.windows);originals=dict(controller._originals)
        self.assertEqual(set(originals),{1,2,3,4})
        backend.operations.clear()
        controller.handle_action('toggle')
        self.assertFalse(controller.running)
        self.assertEqual(backend.windows,before);self.assertEqual(backend.operations,[])
        self.assertEqual(backend.windows[3].state,'minimized')
        self.assertEqual((controller._parked,controller._floating),({3},{4}))
        self.assertEqual((controller._hidden_by_template,controller._manual_minimized),({77},{78}))
        self.assertEqual(controller._originals,originals)
        self.assertEqual(controller.status,'Tiling off — windows left in place.')

    def test_toggle_on_tiles_again_without_capturing_the_tiles_as_originals(self):
        controller,backend=self.spaces()
        originals=deepcopy(controller._originals);tiles={h:backend.windows[h].rect for h in (1,2)}
        controller.handle_action('toggle')
        backend.windows[1]=replace(backend.windows[1],rect=Rect(300,300,500,400))
        snapshots=[];snapshot=backend.snapshot
        backend.snapshot=lambda hwnd:snapshots.append(hwnd) or snapshot(hwnd)
        controller.handle_action('toggle')
        self.assertTrue(controller.running)
        self.assertEqual({h:backend.windows[h].rect for h in (1,2)},tiles)
        self.assertEqual(controller._originals,originals)
        self.assertEqual(originals[1][1]['rect'],[31,41,640,480])
        # The parked window stays aside, the floating one stays out of the grid.
        self.assertEqual((backend.windows[3].state,controller._parked,controller._floating),('minimized',{3},{4}))
        self.assertNotIn(4,[a.window_id for a in controller.profile('d1',1).assignments if a])

    def test_parked_windows_come_back_with_their_space_after_off_and_on(self):
        controller,backend=self.spaces()
        controller.handle_action('toggle');controller.handle_action('toggle')
        controller.switch_space('d1',0)
        self.assertEqual(backend.windows[3].state,'normal');self.assertNotIn(3,controller._parked)
        self.assertIn(3,controller.last_result.placed if controller.last_result else [])
        self.assertIn(3,[a.window_id for a in controller.profile('d1',0).assignments if a])

    def test_stop_takes_back_only_the_frame_it_forced(self):
        controller,backend=self.make(3)
        # 1 was fixed-size and forced; 2 was resizable before tiling; 3 was
        # fixed-size and made itself resizable: not forced.
        controller._originals[1]=(controller._originals[1][0],dict(controller._originals[1][1],style=0x00C00000))
        controller._originals[2]=(controller._originals[2][0],dict(controller._originals[2][1],style=0x00C40000))
        controller._originals[3]=(controller._originals[3][0],dict(controller._originals[3][1],style=0x00C00000))
        backend.styles.update({1:0x10C00000,2:0x10C40000,3:0x10C40000})
        self.assertTrue(backend.force_resizable(1));self.assertFalse(backend.force_resizable(2))
        self.assertEqual(backend.forced,{1})
        before=deepcopy(backend.windows)
        controller.stop()
        self.assertEqual(backend.styles,{1:0x10C00000,2:0x10C40000,3:0x10C40000})
        self.assertEqual([o for o in backend.operations if o[0]=='unforce'],[('unforce',1)])
        self.assertEqual(backend.forced,set())
        self.assertEqual(backend.windows,before)
        self.assertEqual(set(controller._originals),{1,2,3})
        controller.start();controller.stop()
        self.assertEqual([o for o in backend.operations if o[0]=='unforce'],[('unforce',1)])

    def test_stop_flushes_a_pending_always_on_top_check(self):
        controller,backend=self.make(2)
        backend.topmost.add(2);controller._topmost_check=(2,time.monotonic()+60,10)
        controller.stop()
        self.assertEqual(backend.topmost,set());self.assertIsNone(controller._topmost_check)
        # A window always on top by itself is not touched.
        backend.topmost.add(1);controller.start();controller.stop()
        self.assertEqual(backend.topmost,{1})

    def test_quit_restores_nothing(self):
        controller,backend=self.spaces()
        backend.topmost.add(1);controller._topmost_check=(1,time.monotonic()+60,10)
        before=deepcopy(backend.windows);backend.operations.clear()
        restored=[];restore=backend.restore
        backend.restore=lambda *args:restored.append(args) or restore(*args)
        controller.quit()
        self.assertEqual(restored,[]);self.assertEqual(backend.windows,before)
        self.assertEqual(backend.operations,[('drop_topmost',1)])
        self.assertEqual(backend.windows[3].state,'minimized')
        self.assertTrue(backend.stopped);self.assertFalse(controller.running)
        self.assertEqual(controller.status,'Tiling off — windows left in place.')

    def test_a_restart_parks_again_the_minimized_window_of_a_hidden_space(self):
        controller,backend=self.spaces()
        controller.quit()
        restarted=Controller(backend,Repository(self.temporary.name))
        self.assertEqual(restarted.active_spaces['d1'],1)
        self.assertEqual(restarted._parked,{3})
        restarted.start()
        self.assertEqual(backend.windows[3].state,'minimized')
        restarted.switch_space('d1',0)
        self.assertEqual(backend.windows[3].state,'normal');self.assertNotIn(3,restarted._parked)
        restarted.quit()

    def test_the_fake_unforces_like_windows(self):
        backend=FakeBackend([Display('d1','D',Rect(0,0,1920,1080),primary=True)],[record(1)],[])
        backend.styles[1]=0x10C40000
        # Not forced by SmartGrid: left alone.
        self.assertFalse(backend.unforce(1,{'style':0x00C00000}))
        self.assertEqual(backend.styles[1],0x10C40000)
        backend.styles[1]=0x10C00000
        self.assertTrue(backend.force_resizable(1));self.assertEqual(backend.styles[1],0x10C40000)
        self.assertTrue(backend.unforce(1,{'style':0x00C00000}))
        self.assertEqual((backend.styles[1],backend.forced),(0x10C00000,set()))
        self.assertFalse(backend.unforce(1,{'style':0x00C00000}))

    def test_a_window_shown_again_while_smartgrid_was_closed_joins_the_displayed_space(self):
        for pinned in (False,True):
            with self.subTest(pinned=pinned),tempfile.TemporaryDirectory() as directory:
                self.temporary=type('T',(),{'name':directory})()
                controller,backend=self.spaces()
                if pinned:
                    next(a for a in controller.profile('d1',0).assignments if a and a.window_id==3).pinned=True
                    controller._save()
                controller.quit()
                # Restored from the taskbar before SmartGrid starts again.
                backend.show(3)
                restarted=Controller(backend,Repository(directory))
                self.assertFalse(restarted._parked)
                hidden=restarted.profile('d1',0).assignments
                self.assertNotIn(3,[a.window_id for a in hidden if a])
                self.assertEqual([a.app_id for a in hidden if a and a.pinned],['app3'] if pinned else [])
                restarted.start()
                self.assertIn(3,[a.window_id for a in restarted.profile('d1',1).assignments if a])
                self.assertIn(3,restarted._tile_rects)
                self.assertEqual(backend.windows[3].rect,restarted._tile_rects[3][1])
                restarted.quit()

    def small_tiles(self):
        """Five windows in tiles with a side of 180 px or less."""
        backend=FakeBackend([Display('d1','D',Rect(0,0,360,1080),primary=True)],
                            [record(h,f'app{h}') for h in range(1,6)],[])
        controller=Controller(backend,Repository(self.temporary.name))
        controller.start()
        tiles={h:backend.windows[h].rect for h in range(1,6)}
        self.assertLessEqual(max(min(r.width,r.height) for r in tiles.values()),180)
        return controller,backend,tiles

    def test_windows_in_small_tiles_stay_in_the_grid_after_off_and_on(self):
        controller,backend,tiles=self.small_tiles()
        controller.stop();controller.refresh()
        self.assertTrue(all(controller._eligible(w) for w in controller.windows))
        controller.start()
        self.assertEqual({h:backend.windows[h].rect for h in range(1,6)},tiles)
        self.assertEqual(sorted(a.window_id for a in controller.profile('d1',0).assignments if a),[1,2,3,4,5])
        # A small window that was never in a tile is still left out.
        backend.add_window('tip',hwnd=9,rect=Rect(10,10,160,120));controller.refresh()
        self.assertFalse(controller._eligible(controller._window(9)))

    def test_windows_in_small_tiles_stay_in_the_grid_after_a_restart(self):
        controller,backend,tiles=self.small_tiles()
        controller.quit()
        restarted=Controller(backend,Repository(self.temporary.name))
        self.assertEqual(sorted(a.window_id for a in restarted.profile('d1',0).assignments if a),[1,2,3,4,5])
        restarted.start()
        self.assertEqual({h:backend.windows[h].rect for h in range(1,6)},tiles)
        restarted.quit()

    def test_quit_finishes_even_when_turning_tiling_off_fails(self):
        controller,backend=self.make(2)
        def fail(): raise RuntimeError('stop failed')
        controller.stop=fail
        with self.assertRaises(RuntimeError): controller.quit()
        self.assertTrue(backend.stopped);self.assertTrue(controller._closed)


class ForceResizeSettingTests(unittest.TestCase):
    def test_minimum_size_is_ignored_only_when_forcing(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(i) for i in range(1,5)],[])
            backend.minimums[1]=(1500,900)
            controller=Controller(backend,Repository(directory))
            self.assertTrue(controller.settings.force_resize)
            controller.start()
            self.assertIn(1,controller.last_result.placed)
            controller.stop()
            controller.settings.force_resize=False
            controller.start()
            self.assertIn(1,controller.last_result.failures)


class OverflowCompactionTests(unittest.TestCase):
    def test_overflowing_custom_layout_compacts_like_auto(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(i) for i in range(1,8)],[])
            controller=Controller(backend,Repository(directory))
            profile=controller.profile('d1',0)
            profile.preset='custom';profile.tiles=[Tile('a',0,0,1,1)]
            controller.start()
            backend.windows[5].state='minimized';controller.refresh()
            occupants=[a.window_id if a else None for a in controller.profile('d1',0).assignments]
            self.assertEqual(occupants,[1,2,3,4,6,7])

    def test_fitting_custom_layout_keeps_positions(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(i) for i in range(1,4)],[])
            controller=Controller(backend,Repository(directory))
            profile=controller.profile('d1',0)
            profile.preset='custom';profile.tiles=[Tile('a',0,0,.5,1),Tile('b',.5,0,.5,.5),Tile('c',.5,.5,.5,.5)]
            controller.start()
            before=backend.windows[3].rect
            backend.windows[2].state='minimized';controller.refresh()
            self.assertEqual(backend.windows[3].rect,before)


class CustomOverflowReturnTests(unittest.TestCase):
    """A custom layout left longer than its tiles: 'This layout does not have enough tiles.'"""
    @staticmethod
    def tiles():
        return [Tile(f't{r}{c}',c/5,r/3,1/5,1/3) for r in range(3) for c in range(5)]

    def pinned(self, directory, trailing=0, preset='custom'):
        display=Display('d1','D',Rect(0,0,3840,2160),primary=True)
        backend=FakeBackend([display],[record(i,f'app{i}') for i in range(1,16)],[])
        controller=Controller(backend,Repository(directory))
        controller.start()
        pins=[Assignment(f'app{i}',None,True) for i in range(1,16)]
        controller.templates.append(LayoutTemplate('t','T',preset,self.tiles() if preset=='custom' else [],pins+[None]*trailing))
        return controller,backend

    def rects(self, backend):
        return [backend.windows[i].rect for i in range(1,16)]

    def test_window_opened_then_closed_returns_to_the_custom_tiles(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.pinned(directory)
            controller.restore_template('t','d1',0)
            profile=controller.profile('d1',0)
            custom=self.rects(backend)
            self.assertEqual(custom,controller._profile_rects(profile))
            backend.add_window('new',99);controller.refresh()
            self.assertEqual(len(controller.profile('d1',0).assignments),16)
            self.assertNotEqual(self.rects(backend),custom)
            backend.remove_window(99);controller.refresh()
            profile=controller.profile('d1',0)
            self.assertEqual([a.window_id for a in profile.assignments],list(range(1,16)))
            self.assertEqual(self.rects(backend),custom)
            self.assertEqual(controller.last_error,'')
            controller._reflow_all(include_new=True)
            self.assertEqual(self.rects(backend),custom)

    def test_arrange_after_the_overflow_returned(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.pinned(directory)
            controller.restore_template('t','d1',0)
            custom=self.rects(backend)
            backend.add_window('new',99);controller.refresh()
            backend.remove_window(99);controller.refresh()
            controller.arrange('d1')
            self.assertEqual(len(controller.profile('d1',0).assignments),15)
            self.assertEqual(self.rects(backend),custom)
            self.assertEqual(controller.last_error,'')

    def test_live_profile_longer_than_its_tiles_is_placed(self):
        # The state 2.0.53 left behind: 16 entries, the last one empty.
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.pinned(directory)
            controller.restore_template('t','d1',0)
            custom=self.rects(backend)
            controller.profile('d1',0).assignments.append(None)
            controller._reflow_all(include_new=True)
            controller.arrange('d1')
            self.assertEqual(len(controller.profile('d1',0).assignments),15)
            self.assertEqual(self.rects(backend),custom)

    def test_unpinned_window_beyond_the_tiles_takes_the_free_tile(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(i) for i in range(1,5)],[])
            controller=Controller(backend,Repository(directory))
            profile=controller.profile('d1',0)
            profile.preset='custom';profile.tiles=[Tile('a',0,0,.5,1),Tile('b',.5,0,.5,.5),Tile('c',.5,.5,.5,.5)]
            controller.settings.compact_minimize=False
            controller.start()
            self.assertEqual(len(controller.profile('d1',0).assignments),4)
            backend.remove_window(2);controller.refresh()
            profile=controller.profile('d1',0)
            self.assertEqual([a.window_id for a in profile.assignments],[1,4,3])
            self.assertEqual([backend.windows[i].rect for i in (1,4,3)],controller._profile_rects(profile))
            self.assertEqual(controller.last_error,'')

    def test_pin_beyond_the_tiles_keeps_the_auto_overflow(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(i,f'app{i}') for i in range(1,4)],[])
            controller=Controller(backend,Repository(directory))
            profile=controller.profile('d1',0)
            profile.preset='custom';profile.tiles=[Tile('a',0,0,.5,1),Tile('b',.5,0,.5,1)]
            profile.assignments=[Assignment('app1',1),None,Assignment('app3',3,True),None]
            controller.start()
            profile=controller.profile('d1',0)
            self.assertEqual(profile.assignments[2],Assignment('app3',3,True))
            self.assertEqual(len(profile.assignments),3)
            self.assertNotEqual(effective_layout(profile,runtime=True)[0],'custom')
            self.assertEqual(len(controller._profile_rects(profile)),3)

    def test_restoring_a_custom_template_with_trailing_empty_entries(self):
        for trailing in (1,3):
            with tempfile.TemporaryDirectory() as directory:
                controller,backend=self.pinned(directory,trailing)
                result=controller.restore_template('t','d1',0)
                profile=controller.profile('d1',0)
                self.assertEqual(sorted(result.placed),list(range(1,16)))
                self.assertEqual(len(profile.assignments),15)
                self.assertEqual(self.rects(backend),controller._profile_rects(profile))
                self.assertEqual(controller.last_error,'')
                # Not through the template loader either (an edited template).
                edited=SpaceProfile('d1',0,'custom',self.tiles(),[Assignment(f'app{i}',None,True) for i in range(1,16)]+[None]*trailing)
                controller.restore_profile(edited)
                self.assertEqual(len(controller.profile('d1',0).assignments),15)

    def test_failed_restore_leaves_the_profiles_unchanged(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.pinned(directory)
            controller.draft('d1',0)
            profiles=deepcopy(controller.profiles);drafts=deepcopy(controller.drafts)
            undo=controller.history.undo_count
            def fail(*args,**kwargs):
                raise ValueError('This layout does not have enough tiles.')
            controller._place_profile=fail
            with self.assertRaises(ValueError):
                controller.restore_template('t','d1',0)
            self.assertEqual(controller.profiles,profiles)
            self.assertEqual(controller.drafts,drafts)
            self.assertEqual(controller.history.undo_count,undo)

    def test_restore_failing_mid_placement_puts_the_desktop_back(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(i,f'app{i}') for i in range(1,5)],[ApplicationRef('late','Late'),ApplicationRef('new','New')])
            backend.auto_launch=False
            controller=Controller(backend,Repository(directory))
            controller.start()
            # A launch in progress, and an older error.
            controller.restore_profile(SpaceProfile('d1',0,assignments=[Assignment(f'app{i}',None) for i in range(1,5)]+[Assignment('late',None,True)]))
            controller.refresh()
            pending=deepcopy(controller._pending)
            self.assertEqual([p['app_id'] for p in pending.values()],['late'])
            controller.templates.append(LayoutTemplate('t','T','auto',[],[Assignment('app1',None,True),Assignment('new',None,True),Assignment('app2',None,True)]))
            profiles=deepcopy(controller.profiles);hidden=set(controller._hidden_by_template)
            rects={h:w.rect for h,w in backend.windows.items()}
            undo=controller.history.undo_count
            controller.last_error='An older error.'
            place,calls=backend.place,[]
            def fail(hwnd,rect,*args,**kwargs):
                calls.append(hwnd)
                if len(calls)==2:
                    raise OSError('The window stopped answering.')
                return place(hwnd,rect,*args,**kwargs)
            backend.place=fail
            with self.assertRaises(OSError):
                controller.restore_template('t','d1',0)
            backend.place=place
            self.assertGreaterEqual(len(calls),2)
            self.assertTrue({('minimize',3),('minimize',4)}<=set(o[:2] for o in backend.operations))
            self.assertEqual(backend.launches,['late','new'])
            # Windows 3 and 4 were hidden, window 1 moved, 'new' launched.
            self.assertEqual({h:w.state for h,w in backend.windows.items()},{h:'normal' for h in range(1,5)})
            self.assertEqual({h:w.rect for h,w in backend.windows.items()},rects)
            self.assertEqual(controller._hidden_by_template,hidden)
            self.assertEqual(controller.profiles,profiles)
            self.assertEqual(controller._pending,pending)
            self.assertNotIn('late',[p['app_id'] for p in controller._cancelled_launches])
            self.assertEqual(controller.history.undo_count,undo)
            self.assertTrue(controller.running)
            # N1: the error cleared before the attempt is not armed again.
            self.assertEqual(controller.last_error,'')

    def test_restore_that_cannot_be_rolled_back_leaves_an_undo(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(i,f'app{i}') for i in range(1,5)],[])
            controller=Controller(backend,Repository(directory))
            controller.start()
            controller.templates.append(LayoutTemplate('t','T','auto',[],[Assignment(f'app{i}',None,True) for i in (4,3,2,1)]))
            before={h:w.rect for h,w in backend.windows.items()}
            undo=controller.history.undo_count
            place,calls=backend.place,[]
            def fail(hwnd,rect,*args,**kwargs):
                calls.append(hwnd)
                if len(calls)>=2:
                    raise OSError('The window stopped answering.')
                return place(hwnd,rect,*args,**kwargs)
            backend.place=fail
            with self.assertLogs('smartgrid.core.controller','ERROR'), self.assertRaises(OSError):
                controller.restore_template('t','d1',0)
            backend.place=place
            # One window moved and could not be put back: Undo does it.
            self.assertNotEqual({h:w.rect for h,w in backend.windows.items()},before)
            self.assertEqual(controller.history.undo_count,undo+1)
            controller.undo()
            self.assertEqual({h:w.rect for h,w in backend.windows.items()},before)

    def test_successful_restore_and_arrange_clear_an_older_error(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.pinned(directory)
            controller.last_error='This layout does not have enough tiles.'
            controller.restore_template('t','d1',0)
            self.assertEqual(controller.last_error,'')
            controller.last_error='This layout does not have enough tiles.'
            controller.arrange('d1')
            self.assertEqual(controller.last_error,'')
            # A lasting condition is not an old error.
            controller._condition_error('desktop','Still true.')
            controller.arrange('d1')
            self.assertEqual(controller.last_error,'Still true.')

    def test_classic_layouts_with_trailing_empty_entries_are_unchanged(self):
        for preset in ('auto','5x3'):
            for trailing in (0,1,3):
                with tempfile.TemporaryDirectory() as directory:
                    controller,backend=self.pinned(directory,trailing,preset)
                    controller.restore_template('t','d1',0)
                    profile=controller.profile('d1',0)
                    self.assertEqual(profile.preset,preset)
                    self.assertEqual([a.window_id for a in profile.assignments],list(range(1,16)))
                    self.assertEqual(effective_layout(profile,runtime=True)[0],'5x3')
                    self.assertEqual(controller.last_error,'')


class WindowApplicationTests(unittest.TestCase):
    def test_refresh_adds_the_applications_of_open_windows(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1,'listed')],[ApplicationRef('listed','Listed','listed.exe')])
            controller=Controller(backend,Repository(directory))
            controller.refresh_apps()
            listed=next(a for a in controller.apps if a.id=='listed')
            # Changed since the catalogue was read, and a program started since.
            backend.apps['listed']=ApplicationRef('listed','Renamed','other.exe')
            backend.apps['late']=ApplicationRef('late','Late App','late.exe','','late.png')
            backend.windows[2]=record(2,'late')
            controller.refresh()
            apps={a.id:a for a in controller.apps}
            self.assertEqual(apps['late'],ApplicationRef('late','Late App','late.exe','','late.png'))
            self.assertEqual(apps['listed'],listed)
            self.assertEqual(len(controller.apps),2)
            same=controller.apps
            controller.refresh()
            self.assertIs(controller.apps,same)

    def test_name_and_icon_read_after_the_scan_reach_the_merged_entry(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1,'listed'),record(2,'late')],[ApplicationRef('listed','Listed','listed.exe')])
            backend.apps['late']=ApplicationRef('late','late',r'C:\late.exe')
            controller=Controller(backend,Repository(directory))
            controller.refresh_apps()
            notified=[]
            controller.subscribe(lambda *args:notified.append(1))
            listed=next(a for a in controller.apps if a.id=='listed')
            # The backend completes its refs later, from its worker thread.
            backend.apps['late']=ApplicationRef('late','Late App',r'C:\late.exe','','late.png')
            backend.apps['listed']=replace(backend.apps['listed'],name='Renamed')
            before=controller.apps
            controller._handle_event({'type':'apps','hwnd':0})
            apps={a.id:a for a in controller.apps}
            self.assertEqual(apps['late'],ApplicationRef('late','Late App',r'C:\late.exe','','late.png'))
            self.assertIs(apps['listed'],listed)
            self.assertEqual([a.id for a in controller.apps],[a.id for a in before])
            self.assertIsNot(controller.apps,before)
            self.assertTrue(notified)
            # Nothing new: no new list, no notification.
            del notified[:];same=controller.apps
            controller._handle_event({'type':'apps','hwnd':0})
            self.assertIs(controller.apps,same)
            self.assertFalse(notified)

    def test_builtin_exclusions_match_the_executable_name_of_an_unlisted_application(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            obs,snip=r'exe:c:\apps\obs64.exe',r'exe:c:\apps\tool.exe'
            backend=FakeBackend([display],[record(1,obs),record(2,snip),record(3,'listed')],[ApplicationRef('listed','OBS Studio','listed.exe')])
            # Not in the Start menu: named by their file description.
            backend.apps[obs]=ApplicationRef(obs,'OBS Studio',r'C:\Apps\obs64.exe','','obs.png')
            backend.apps[snip]=ApplicationRef(snip,'Tool',r'C:\Apps\obs.exe')
            controller=Controller(backend,Repository(directory))
            controller.start()
            windows={w.ref.hwnd:w for w in controller.windows}
            self.assertEqual(next(a.name for a in controller.apps if a.id==obs),'OBS Studio')
            # 'obs64' is no keyword; the description 'OBS Studio' must not make it one.
            self.assertFalse(controller._ruled_out(windows[1]))
            # The executable name still is what a keyword matches.
            self.assertTrue(controller._ruled_out(windows[2]))
            # A Start menu name is matched as before.
            self.assertTrue(controller._ruled_out(windows[3]))

    def test_former_identity_is_resolved_without_a_second_application(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            alias,explorer='aumid:microsoft.windows.explorer',r'exe:c:\windows\explorer.exe'
            backend=FakeBackend([display],[record(1,'other')],[ApplicationRef(explorer,'File Explorer',r'C:\Windows\explorer.exe','','explorer.ico')])
            backend.aliases={alias:explorer};backend.auto_launch=False
            controller=Controller(backend,Repository(directory))
            controller.start();controller.refresh_apps()
            self.assertEqual(controller.app_aliases,{alias:explorer})
            self.assertNotIn(alias,[a.id for a in controller.apps])
            # A template saved under the former identity opens the application
            # and waits for the window under the identity it reports.
            controller.templates.append(LayoutTemplate('t','T','auto',[],[Assignment(alias,None,True)]))
            controller.restore_template('t','d1',0)
            self.assertEqual(backend.launches,[explorer])
            self.assertEqual(controller.profile('d1',0).assignments[0].app_id,explorer)
            backend.add_window(explorer,9);controller.refresh()
            self.assertEqual(controller.profile('d1',0).assignments[0].window_id,9)
            self.assertFalse(controller._pending)
            # An arrangement still holding the former identity names it.
            controller.profile('d1',0).assignments.append(Assignment(alias,None,True))
            controller.refresh()
            named=next(a for a in controller.apps if a.id==alias)
            self.assertEqual((named.name,named.executable,named.icon_path,named.installed),('File Explorer',r'C:\Windows\explorer.exe','explorer.ico',False))

    def test_window_applications_do_not_stand_for_the_catalogue(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1,'open')],[ApplicationRef('closed','Closed')])
            backend.auto_launch=False
            controller=Controller(backend,Repository(directory))
            controller.start()
            self.assertEqual([a.id for a in controller.apps],['open'])
            # The installed applications are still read before a restore.
            controller.restore_profile(SpaceProfile('d1',0,assignments=[Assignment('closed',None,True)]))
            self.assertEqual(backend.launches,['closed'])

    def test_pinned_portable_executable_is_looked_for_when_restored(self):
        """A portable app pinned before a restart: in no catalogue, not running,
        its file found when the layout is applied, then launched."""
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1,'open')],[])
            backend.auto_launch=False
            portable='exe:c:\\tools\\code.exe'
            looked=[]
            def resolve(app_id):
                looked.append((app_id,controller._lock._is_owned()))
                backend.apps[app_id]=ApplicationRef(app_id,'code',app_id[4:])
                return backend.apps[app_id]
            backend.resolve_application=resolve
            controller=Controller(backend,Repository(directory))
            controller.start()
            result=controller.restore_profile(SpaceProfile('d1',0,assignments=[Assignment(portable,None,True)]))
            # Looked for before the lock is taken: a dead share never holds the scans.
            self.assertEqual((looked[0],backend.launches),((portable,False),[portable]))
            self.assertIn(portable,[a.id for a in controller.apps])
            self.assertNotIn(portable,getattr(result,'unavailable',[]))

    def test_unavailable_portable_card_click_looks_again_outside_the_lock(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1,'open')],[])
            backend.auto_launch=False
            portable='exe:e:\\usb\\tool.exe'
            looked=[]
            def resolve(app_id):
                looked.append(controller._lock._is_owned())
                backend.apps[app_id]=ApplicationRef(app_id,'tool',app_id[4:])
                return backend.apps[app_id]
            backend.resolve_application=resolve
            controller=Controller(backend,Repository(directory))
            controller.start()
            controller.profile('d1',0).assignments=[Assignment(portable,None,True)]
            controller.activate_reserved('d1',0,0)
            self.assertEqual((looked[0],backend.launches),(False,[portable]))


class SwapArrowTests(unittest.TestCase):
    def arrows(self, count, focused, preset='auto', tiles=()):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(i) for i in range(1,count+1)],[])
            controller=Controller(backend,Repository(directory))
            profile=controller.profile('d1',0);profile.preset=preset;profile.tiles=list(tiles)
            controller.start()
            controller._swap_hwnd=focused;controller._swap_snapshot=controller._snapshot()
            return sorted((d,t) for d,t,x,y,_ in controller.swap_hints()[2])

    def test_focus_layout_large_tile_shows_both_right_neighbours(self):
        self.assertEqual(self.arrows(3,1),[('right',1),('right',2)])

    def test_grid_middle_tile_shows_all_four_sides(self):
        self.assertEqual(self.arrows(9,5),[('down',7),('left',3),('right',5),('up',1)])

    def test_custom_layout_with_t_junction(self):
        tiles=[Tile('a',0,0,.5,.5),Tile('b',.5,0,.5,1),Tile('c',0,.5,.25,.5),Tile('d',.25,.5,.25,.5)]
        self.assertEqual(self.arrows(4,2,'custom',tiles),[('left',0),('left',3)])
        self.assertEqual(self.arrows(4,3,'custom',tiles),[('right',3),('up',0)])

    def swap(self, count, focused, direction):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(i) for i in range(1,count+1)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            backend.foreground_hwnd=focused;controller.begin_swap()
            controller.swap_direction(direction)
            return [a.window_id if a else None for a in controller.profile('d1',0).assignments]

    def test_arrow_keys_never_swap_beyond_a_neighbour(self):
        # Master with two stacked windows: nothing above or below the master.
        self.assertEqual(self.swap(3,1,'up'),[1,2,3])
        self.assertEqual(self.swap(3,1,'down'),[1,2,3])
        # 5 windows in 3x2: the bottom-middle window has no window on its right.
        self.assertEqual(self.swap(5,5,'right'),[1,2,3,4,5])
        self.assertEqual(self.swap(5,5,'left'),[1,2,3,5,4])
        self.assertEqual(self.swap(5,5,'up'),[1,5,3,4,2])

    def test_pinned_windows_are_swap_neighbours(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(i) for i in range(1,5)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            for assignment in controller.profile('d1',0).assignments: assignment.pinned=True
            backend.foreground_hwnd=1;controller.begin_swap()
            self.assertEqual(sorted((d,t) for d,t,x,y,_ in controller.swap_hints()[2]),[('down',2),('right',1)])
            controller.swap_direction('right')
            self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments],[2,1,3,4])

    def test_no_swap_arrow_is_drawn_while_the_swapped_windows_are_placed(self):
        # The new tile's arrows must never be drawn on the old window rect.
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(i) for i in range(1,5)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            seen=[];place=backend.place
            def spy(hwnd,rect,*args,**kwargs):
                seen.append(controller._placing);return place(hwnd,rect,*args,**kwargs)
            backend.place=spy
            backend.foreground_hwnd=1;controller.begin_swap();controller.swap_direction('down')
            self.assertTrue(seen);self.assertTrue(all(seen))
            self.assertFalse(controller._placing)

    def test_no_focus_outline_is_drawn_while_a_closed_window_is_rearranged(self):
        # The windows left move to new tiles: the outline waits for them.
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(i) for i in range(1,5)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            seen=[];guides=[];place=backend.place
            def spy(hwnd,rect,*args,**kwargs):
                seen.append(controller._placing);return place(hwnd,rect,*args,**kwargs)
            backend.place=spy;controller.subscribe_placing(lambda:guides.append(controller._placing))
            backend.remove_window(4);controller.refresh()
            self.assertTrue(seen);self.assertTrue(all(seen))
            self.assertIn(1,guides);self.assertEqual(controller._placing,0)

    def test_focus_outline_goes_as_soon_as_a_tiled_window_closes(self):
        # Before the rescan and the arrangement: not at the next 100 ms tick.
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(i) for i in range(1,5)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            hidden=[];controller.subscribe_placing(lambda:hidden.append(len(controller.windows)))
            controller._enqueue_event({'type':'title','hwnd':4});controller._enqueue_event({'type':'destroyed','hwnd':99})
            self.assertFalse(hidden)
            controller._enqueue_event({'type':'destroyed','hwnd':4})
            self.assertEqual(hidden,[4])

    def test_every_arrow_key_target_has_an_arrow(self):
        from smartgrid.core.geometry import auto_preset, capacity, resolve_layout, edge_neighbors, swap_neighbor
        for count in range(2,10):
            preset=auto_preset(count)
            rects=resolve_layout(Rect(0,0,1920,1040),capacity(preset),preset=preset)
            for index in range(count):
                for direction in ('left','right','up','down'):
                    target=swap_neighbor(rects,index,direction,set(range(count)))
                    shown=[i for i,_ in edge_neighbors(rects,index,direction,set(range(count)))]
                    self.assertEqual(target is None,not shown)
                    if target is not None: self.assertIn(target,shown)


class OverlayApplicationTests(unittest.TestCase):
    def test_added_overlay_applications_float_while_the_overlay_list_is_on(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1),record(2)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            window=controller._window(2)
            controller.settings.overlay_apps_added=[window.app_id]
            self.assertTrue(controller._ruled_out(window))
            controller.settings.builtin_exclusions=False
            self.assertFalse(controller._ruled_out(window))


class SeveralPinsTests(unittest.TestCase):
    def setup(self, directory, count):
        display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
        backend=FakeBackend([display],[record(i,'chrome') for i in range(1,count+1)]+[record(9,'editor')],[ApplicationRef('chrome','Chrome')])
        controller=Controller(backend,Repository(directory));controller.start()
        return backend,controller

    def test_several_windows_of_one_application_keep_their_own_pinned_tile(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.setup(directory,3)
            profile=controller.profile('d1',0)
            for i in (0,2): profile.assignments[i].pinned=True
            pins=[(i,a.window_id) for i,a in enumerate(profile.assignments) if a and a.pinned]
            controller.refresh()
            self.assertEqual([(i,a.window_id) for i,a in enumerate(controller.profile('d1',0).assignments) if a and a.pinned],pins)
            self.assertEqual(len({w for _,w in pins}),2)

    def test_a_pinned_card_stays_below_a_maximized_or_fullscreen_window(self):
        for state in ('maximized','fullscreen'):
            with tempfile.TemporaryDirectory() as directory:
                backend,controller=self.setup(directory,2)
                profile=controller.profile('d1',0)
                for a in profile.assignments[:2]: a.pinned=True
                del backend.windows[profile.assignments[1].window_id];controller.refresh()
                card=controller.reserved_slots()
                self.assertEqual([(s['index'],s['state']) for s in card],[(1,'NO WINDOW')])
                # Covered, then left: the card is there the whole time.
                tiled=backend.windows[9].rect
                backend.windows[9]=replace(backend.windows[9],state=state,rect=Rect(0,0,1920,1080));controller.refresh()
                self.assertEqual(controller.reserved_slots(),card,state)
                backend.windows[9]=replace(backend.windows[9],state='normal',rect=tiled);controller.refresh()
                self.assertEqual(controller.reserved_slots(),card,state)

    def test_a_closed_pinned_window_leaves_a_closed_card_not_its_sibling(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.setup(directory,2)
            profile=controller.profile('d1',0)
            for a in profile.assignments[:2]: a.pinned=True
            closed=profile.assignments[1].window_id
            del backend.windows[closed];controller.refresh()
            assignments=controller.profile('d1',0).assignments
            self.assertIsNotNone(assignments[0].window_id)
            self.assertIsNone(assignments[1].window_id)
            self.assertEqual([(s['index'],s['state']) for s in controller.reserved_slots()],[(1,'NO WINDOW')])
            # Its card opens a new window for that tile; the sibling stays in place.
            sibling=assignments[0].window_id
            controller.activate_reserved('d1',0,1)
            assignments=controller.profile('d1',0).assignments
            self.assertEqual(backend.launches,['chrome'])
            backend.add_window('chrome',hwnd=20);controller.refresh()
            assignments=controller.profile('d1',0).assignments
            self.assertEqual(assignments[0].window_id,sibling)
            self.assertNotIn(assignments[1].window_id,(None,sibling))

    def single_instance(self, directory, pinned=True):
        """Two chrome tiles restored with one chrome window open; the launch
        for the second tile opens no new window."""
        display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
        backend=FakeBackend([display],[record(1,'chrome')],[ApplicationRef('chrome','Chrome')])
        backend.auto_launch=False
        controller=Controller(backend,Repository(directory))
        controller.restore_profile(SpaceProfile('d1',0,'2x2',assignments=[
            Assignment('chrome',None,True),Assignment('chrome',None,pinned)]))
        self.assertEqual(backend.launches,['chrome'])
        controller.refresh()
        return backend,controller

    def elapse(self, controller, seconds):
        for pending in controller._pending.values():
            pending['created']-=seconds
            if 'open_since' in pending: pending['open_since']-=seconds
        controller.refresh()

    def test_launch_of_an_already_open_application_expires_to_a_closed_card(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.single_instance(directory)
            self.elapse(controller,29)
            self.assertEqual([(s['index'],s['state']) for s in controller.reserved_slots()],[(1,'OPENING')])
            notified=[];controller.subscribe(lambda:notified.append(1))
            self.elapse(controller,2)
            self.assertEqual((controller._pending,controller._cancelled_launches),({},[]))
            self.assertEqual([(s['index'],s['state']) for s in controller.reserved_slots()],[(1,'NO WINDOW')])
            self.assertTrue(notified)
            self.assertEqual(controller.last_error,'')
            self.assertEqual(Repository(directory).load_session()['pending'],[])
            # The card still opens the application.
            controller.activate_reserved('d1',0,1)
            self.assertEqual(backend.launches,['chrome','chrome'])
            self.assertTrue(controller._pending)

    def test_late_window_fills_the_pinned_tile_of_an_expired_launch(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.single_instance(directory)
            self.elapse(controller,31);self.assertFalse(controller._pending)
            late=backend.add_window('chrome',hwnd=20).ref.hwnd;controller.refresh()
            self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments[:2]],[1,late])
            self.assertNotIn(late,controller._floating)

    def test_expired_launch_releases_an_unpinned_tile(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.single_instance(directory,pinned=False)
            self.elapse(controller,119);self.assertTrue(controller._pending)
            self.elapse(controller,2)
            self.assertFalse(controller._pending)
            self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments if a],[1])
            self.assertEqual(controller.last_error,'')
            late=backend.add_window('chrome',hwnd=20).ref.hwnd;controller.refresh()
            self.assertIn(late,[a.window_id for a in controller.profile('d1',0).assignments if a])

    def test_launch_expires_when_the_open_window_floats(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.single_instance(directory)
            controller._floating.add(1);controller.refresh()
            self.elapse(controller,31)
            self.assertFalse(controller._pending)

    def test_launch_does_not_expire_while_a_window_is_held(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.single_instance(directory,pinned=False)
            controller._interacting.add(1);self.elapse(controller,121)
            self.assertTrue(controller._pending)
            controller._interacting.clear();controller.refresh()
            self.assertFalse(controller._pending)

    def test_launch_without_any_open_window_does_not_expire(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.single_instance(directory)
            backend.remove_window(1);controller.refresh()
            self.elapse(controller,121)
            self.assertTrue(controller._pending)
            self.assertIn('Chrome',controller.last_error)

    def test_each_new_window_restarts_the_wait_of_the_other_launches(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[],[ApplicationRef('chrome','Chrome')]);backend.auto_launch=False
            controller=Controller(backend,Repository(directory))
            controller.restore_profile(SpaceProfile('d1',0,'2x2',assignments=[Assignment('chrome',None,True) for _ in range(3)]))
            self.elapse(controller,60);self.assertEqual(len(controller._pending),3)
            for hwnd,left in ((20,2),(21,1)):
                backend.add_window('chrome',hwnd=hwnd);controller.refresh()
                self.elapse(controller,20)
                self.assertEqual(len(controller._pending),left)
            self.elapse(controller,11);self.assertFalse(controller._pending)


    def test_slow_window_keeps_its_unpinned_place(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1,'chrome'),record(2,'notepad')],[ApplicationRef('chrome','Chrome')])
            backend.auto_launch=False
            controller=Controller(backend,Repository(directory))
            controller.restore_profile(SpaceProfile('d1',0,'2x2',assignments=[
                Assignment('chrome'),Assignment('chrome'),Assignment('notepad')]))
            controller.refresh();self.elapse(controller,60)
            late=backend.add_window('chrome',hwnd=20).ref.hwnd;controller.refresh()
            self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments if a],[1,late,2])

    def test_no_slow_launch_warning_while_the_application_has_a_window(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[],[ApplicationRef('chrome','Chrome')]);backend.auto_launch=False
            controller=Controller(backend,Repository(directory))
            controller.restore_profile(SpaceProfile('d1',0,'2x2',assignments=[Assignment('chrome') for _ in range(3)]))
            self.elapse(controller,100)
            backend.add_window('chrome',hwnd=20);controller.refresh()
            self.elapse(controller,25)
            self.assertEqual((len(controller._pending),controller.last_error),(2,''))
            # Its only window closes: it is waited for again, with the warning.
            backend.remove_window(20);controller.refresh()
            self.assertIn('Chrome',controller.last_error)


class CrossDisplayDropTests(unittest.TestCase):
    def make(self, directory, assignments, preset='auto', tiles=(), windows=()):
        displays=[Display(f'd{i+1}',f'D{i+1}',Rect(1920*i,0,1920,1080),primary=not i) for i in range(2)]
        backend=FakeBackend(displays,[record(1,'app','d2'),*windows],[ApplicationRef('app','App'),ApplicationRef('other','Other')])
        backend.auto_launch=False
        controller=Controller(backend,Repository(directory))
        controller.profiles[('d1',0)]=SpaceProfile('d1',0,preset,list(tiles),assignments)
        controller.start()
        return backend,controller

    def drop(self, backend, controller, index, hwnd=1):
        rect=controller.resolved_rects('d1',0)[index]
        controller._handle_event({'type':'move_start','hwnd':hwnd})
        backend.cursor=(rect.x+rect.width//2,rect.y+rect.height//2)
        backend.windows[hwnd]=replace(backend.windows[hwnd],rect=Rect(rect.x+5,rect.y+5,640,480),display_id='d1')
        controller._handle_event({'type':'move_end','hwnd':hwnd});controller.refresh()

    def tiles(self, controller, display='d1'):
        return [(a.app_id,a.window_id,a.pinned) if a else None for a in controller.profile(display,0).assignments]

    def test_the_empty_pinned_tile_is_filled(self):
        # Aimed at, or elsewhere on its display.
        for aimed in (1,0):
            with self.subTest(aimed=aimed),tempfile.TemporaryDirectory() as directory:
                backend,controller=self.make(directory,[Assignment('note'),Assignment('app',None,True)],windows=[record(2,'note')])
                self.drop(backend,controller,aimed)
                self.assertEqual(self.tiles(controller),[('note',2,False),('app',1,True)])
                self.assertEqual((self.tiles(controller,'d2'),controller.reserved_slots()),([],[]))
                self.assertEqual(backend.windows[1].rect,controller.resolved_rects('d1',0)[1])

    def test_the_pinned_tile_aimed_at_is_chosen(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory,[Assignment('app',None,True) for _ in range(3)])
            self.drop(backend,controller,1)
            self.assertEqual([t[1] for t in self.tiles(controller)],[None,1,None])

    def test_a_tile_reserved_for_another_app_is_not_taken(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory,[Assignment('other',None,True)])
            self.drop(backend,controller,0)
            self.assertEqual(self.tiles(controller),[('other',None,True),('app',1,False)])

    def test_the_empty_custom_tile_aimed_at_is_filled(self):
        with tempfile.TemporaryDirectory() as directory:
            thirds=[Tile(str(i),i/3,0,1/3,1) for i in range(3)]
            backend,controller=self.make(directory,[None,None,None],'custom',thirds)
            self.drop(backend,controller,1)
            self.assertEqual(self.tiles(controller),[None,('app',1,False),None])

    def test_the_launch_of_the_filled_tile_is_forgotten(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory,[Assignment('app',None,True)])
            controller.activate_reserved('d1',0,0);self.assertTrue(controller._pending)
            self.drop(backend,controller,0)
            self.assertFalse(controller._pending)
            late=backend.add_window('app',hwnd=20).ref.hwnd;controller.refresh()
            self.assertEqual([t[1] for t in self.tiles(controller)],[1,late])

    def test_the_drop_is_undone(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory,[Assignment('app',None,True)])
            self.drop(backend,controller,0)
            controller.undo()
            self.assertEqual(self.tiles(controller),[('app',None,True)])
            self.assertEqual([t[1] for t in self.tiles(controller,'d2')],[1])


    def test_undo_puts_the_dropped_window_back_in_its_tile_on_its_display(self):
        for refuse in (False,True):
            with self.subTest(refuse=refuse),tempfile.TemporaryDirectory() as directory:
                backend,controller=self.make(directory,[Assignment('note',2)],windows=[record(2,'note')])
                before={h:(backend.windows[h].display_id,backend.windows[h].rect) for h in (1,2)}
                self.assertEqual(before[1],('d2',controller.resolved_rects('d2',0)[0]))
                self.drop(backend,controller,0)
                self.assertEqual([t[1] for t in self.tiles(controller)],[2,1])
                if refuse:
                    # More than its position differs from its saved state.
                    backend.styles[1]=0x00040000
                    backend.restore=lambda hwnd,snapshot: False
                controller.handle_action('undo')
                controller._guard_slots()
                self.assertEqual([t[1] for t in self.tiles(controller)],[2])
                self.assertEqual([t[1] for t in self.tiles(controller,'d2')],[1])
                self.assertEqual({h:(backend.windows[h].display_id,backend.windows[h].rect) for h in (1,2)},before)
                self.assertEqual(controller._tile_rects[1],before[1])
                self.assertEqual(controller.status,'Arrangement restored.')


class SameDisplayDropTests(unittest.TestCase):
    def make(self, directory, assignments, preset='auto', tiles=()):
        display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
        backend=FakeBackend([display],[record(1,'app'),record(2,'note'),record(3,'note')],
                            [ApplicationRef('app','App'),ApplicationRef('other','Other')])
        backend.auto_launch=False
        controller=Controller(backend,Repository(directory))
        controller.profiles[('d1',0)]=SpaceProfile('d1',0,preset,list(tiles),assignments)
        controller.start()
        return backend,controller

    def drop(self, backend, controller, index, hwnd=1):
        before=backend.windows[hwnd].rect
        backend.cursor=(before.x+before.width//2,before.y+20)
        rect=controller.resolved_rects('d1',0)[index]
        controller._handle_event({'type':'move_start','hwnd':hwnd})
        backend.cursor=(rect.x+rect.width//2,rect.y+rect.height//2)
        backend.windows[hwnd]=replace(backend.windows[hwnd],rect=Rect(rect.x+5,rect.y+5,before.width,before.height))
        controller._handle_event({'type':'move_end','hwnd':hwnd});controller.refresh()

    def tiles(self, controller):
        return [(a.app_id,a.window_id,a.pinned) if a else None for a in controller.profile('d1',0).assignments]

    def test_an_unpinned_window_takes_the_pin_and_leaves_no_hole(self):
        for assignments,aimed,expected in (
                ([Assignment('app',1),Assignment('note',2),Assignment('note',3),Assignment('app',None,True)],3,
                 [('note',2,False),('note',3,False),('app',1,True)]),
                ([Assignment('app',None,True),Assignment('note',2),Assignment('app',1),Assignment('note',3)],0,
                 [('app',1,True),('note',2,False),('note',3,False)])):
            with self.subTest(aimed=aimed),tempfile.TemporaryDirectory() as directory:
                backend,controller=self.make(directory,assignments)
                self.drop(backend,controller,aimed)
                self.assertEqual(self.tiles(controller),expected)
                self.assertFalse(controller.reserved_slots())
                self.assertEqual(len(controller.resolved_rects('d1',0)),3)

    def test_a_custom_layout_keeps_the_tile_left_empty(self):
        with tempfile.TemporaryDirectory() as directory:
            quarters=[Tile(str(i),i/4,0,1/4,1) for i in range(4)]
            backend,controller=self.make(directory,
                [Assignment('app',1),Assignment('note',2),Assignment('note',3),Assignment('app',None,True)],'custom',quarters)
            self.drop(backend,controller,3)
            self.assertEqual(self.tiles(controller),[None,('note',2,False),('note',3,False),('app',1,True)])
            self.assertEqual(backend.windows[1].rect,controller.resolved_rects('d1',0)[3])

    def test_a_pinned_window_or_the_pin_of_another_app_is_swapped(self):
        for first,pin in ((Assignment('app',1,True),Assignment('app',None,True)),(Assignment('app',1),Assignment('other',None,True))):
            with self.subTest(pin=pin.app_id),tempfile.TemporaryDirectory() as directory:
                backend,controller=self.make(directory,[first,Assignment('note',2),Assignment('note',3),pin])
                self.drop(backend,controller,3)
                self.assertEqual(self.tiles(controller),[(pin.app_id,None,True),('note',2,False),('note',3,False),('app',1,first.pinned)])

    def test_the_drop_is_undone(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory,
                [Assignment('app',1),Assignment('note',2),Assignment('note',3),Assignment('app',None,True)])
            before=self.tiles(controller)
            self.drop(backend,controller,3);self.assertNotEqual(self.tiles(controller),before)
            controller.undo();self.assertEqual(self.tiles(controller),before)

    def test_a_launch_follows_the_tile_swapped_while_it_opens(self):
        for first,waited in ((Assignment('app',1,True),'app'),(Assignment('app',1),'other')):
            with self.subTest(waited=waited),tempfile.TemporaryDirectory() as directory:
                backend,controller=self.make(directory,[first,Assignment('note',2),Assignment('note',3),Assignment(waited,None,True)])
                controller.activate_reserved('d1',0,3)
                self.drop(backend,controller,3)
                self.assertEqual([k[2] for k in controller._pending],[0])
                self.assertEqual([(s['index'],s['state']) for s in controller.reserved_slots()],[(0,'OPENING')])
                late=backend.add_window(waited,hwnd=20).ref.hwnd;controller.refresh()
                self.assertEqual([t[1] for t in self.tiles(controller)],[late,2,3,1])
                self.assertFalse(controller._pending)

    def test_launches_follow_their_tiles(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory,[Assignment('app',1),Assignment('note',2),Assignment('note',3),
                Assignment('app',None,True),Assignment('other',None,True)])
            controller.activate_reserved('d1',0,3);controller.activate_reserved('d1',0,4)
            self.assertEqual(sorted(k[2] for k in controller._pending),[3,4])
            self.drop(backend,controller,3)
            self.assertEqual({k[2]:p['app_id'] for k,p in controller._pending.items()},{3:'other'})
            late=backend.add_window('other',hwnd=20).ref.hwnd;controller.refresh()
            self.assertEqual(self.tiles(controller)[2:],[('app',1,True),('other',late,True)])


class ReplacedArrangementLaunchTests(unittest.TestCase):
    """An arrangement replaced while its applications open."""
    def make(self, directory, count=1):
        display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
        backend=FakeBackend([display],[record(1,'note')],[ApplicationRef('app','App'),ApplicationRef('other','Other')])
        backend.auto_launch=False
        controller=Controller(backend,Repository(directory))
        controller.profiles[('d1',0)]=SpaceProfile('d1',0,assignments=[Assignment('note',1)]+[Assignment('app',None,True) for _ in range(count)])
        controller.start()
        for i in range(count): controller.activate_reserved('d1',0,i+1)
        self.assertEqual(backend.launches,['app']*count)
        return backend,controller

    def tiles(self, controller):
        return [(a.app_id,a.window_id) if a else None for a in controller.profile('d1',0).assignments]

    def arrive(self, backend, controller, hwnd=20, app='app'):
        backend.add_window(app,hwnd=hwnd);controller.refresh()
        self.assertNotIn(hwnd,controller._floating)

    def test_apply_keeps_the_launch_of_a_moved_tile(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory)
            controller.swap_draft('d1',0,0,1);controller.apply_drafts()
            self.assertEqual(backend.launches,['app'])
            self.assertEqual([(s['index'],s['state']) for s in controller.reserved_slots()],[(0,'OPENING')])
            self.arrive(backend,controller)
            self.assertEqual((self.tiles(controller),controller._pending),([('app',20),('note',1)],{}))

    def test_apply_keeps_a_window_that_arrived_during_the_edit(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory)
            controller.swap_draft('d1',0,0,1)
            self.arrive(backend,controller)
            controller.apply_drafts()
            self.assertEqual((self.tiles(controller),backend.launches),([('app',20),('note',1)],['app']))
            self.assertFalse(controller._floating)

    def test_a_window_whose_tile_was_cleared_does_not_take_another_tile(self):
        # Tile 2 is empty before the edit, or its window arrives during it.
        for arrived in (False,True):
            with self.subTest(arrived=arrived),tempfile.TemporaryDirectory() as directory:
                display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
                backend=FakeBackend([display],[record(1,'app')],[ApplicationRef('app','App')]);backend.auto_launch=False
                controller=Controller(backend,Repository(directory))
                controller.profiles[('d1',0)]=SpaceProfile('d1',0,assignments=[Assignment('app',1),Assignment('app',None,True)])
                controller.start()
                if arrived: controller.activate_reserved('d1',0,1)
                controller.set_assignment('d1',0,0,None)
                if arrived: self.arrive(backend,controller)
                controller.apply_drafts()
                self.assertEqual(self.tiles(controller),[None,('app',20 if arrived else None)])
                self.assertEqual(controller._floating,{1})

    def opening(self, directory, displays=1):
        """On each display, tile 1 holds a window of the app, tile 2 opens one."""
        shown=[Display(f'd{i+1}',f'D{i+1}',Rect(1920*i,0,1920,1080),primary=not i) for i in range(displays)]
        backend=FakeBackend(shown,[record(i+1,'app',d.id) for i,d in enumerate(shown)],[ApplicationRef('app','App')])
        backend.auto_launch=False
        controller=Controller(backend,Repository(directory))
        for i,d in enumerate(shown):
            controller.profiles[(d.id,0)]=SpaceProfile(d.id,0,assignments=[Assignment('app',i+1),Assignment('app',None,True)])
        controller.start()
        for d in shown: controller.activate_reserved(d.id,0,1)
        return backend,controller

    def test_a_cleared_window_stays_out_when_the_awaited_tile_is_moved(self):
        for clears_first in (True,False):
            with self.subTest(clears_first=clears_first),tempfile.TemporaryDirectory() as directory:
                backend,controller=self.opening(directory)
                if clears_first:
                    controller.set_assignment('d1',0,0,None);controller.swap_draft('d1',0,0,1)
                else:
                    controller.swap_draft('d1',0,0,1);controller.set_assignment('d1',0,1,None)
                self.arrive(backend,controller)
                controller.apply_drafts()
                self.assertEqual([t for t in self.tiles(controller) if t],[('app',20)])
                self.assertEqual((controller._floating,backend.launches),({1},['app']))

    def test_edits_on_two_displays_are_applied_together(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.opening(directory,2)
            for d in ('d1','d2'):
                controller.set_assignment(d,0,0,None);controller.swap_draft(d,0,0,1)
            self.arrive(backend,controller,20);self.arrive(backend,controller,21)
            controller.apply_drafts()
            held=[[a.window_id for a in controller.profile(d,0).assignments if a] for d in ('d1','d2')]
            self.assertEqual((sorted(sum(held,[])),controller._floating),([20,21],{1,2}))
            self.assertEqual([len(h) for h in held],[1,1])

    def test_an_edit_undone_then_made_again_starts_from_the_current_windows(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.opening(directory)
            controller.set_assignment('d1',0,0,None);controller.undo_draft('d1',0)
            self.assertFalse(controller.draft('d1',0).dirty)
            self.arrive(backend,controller)
            # Both windows are in the arrangement the second edit starts from.
            controller.set_assignment('d1',0,1,None)
            controller.apply_drafts()
            self.assertEqual([t for t in self.tiles(controller) if t],[('app',1)])
            self.assertEqual(controller._floating,{20})

    def test_the_window_of_a_cleared_awaited_tile_floats(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory,2)
            controller.set_assignment('d1',0,1,None)
            self.arrive(backend,controller)
            controller.apply_drafts()
            self.assertEqual(self.tiles(controller)[1:],[None,('app',None)])
            self.assertEqual(controller._floating,{20})

    def test_apply_launches_only_the_tiles_added(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory,2)
            for i in (3,4): controller.set_assignment('d1',0,i,Assignment('app' if i==3 else 'other'))
            controller.apply_drafts()
            self.assertEqual(backend.launches,['app','app','app','other'])
            self.assertEqual(sorted(k[2] for k in controller._pending),[1,2,3,4])

    def test_apply_cancels_the_launch_of_a_cleared_tile(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory)
            controller.set_assignment('d1',0,1,None);controller.apply_drafts()
            self.assertFalse(controller._pending)
            backend.add_window('app',hwnd=20);controller.refresh()
            self.assertIn(20,controller._floating)

    def test_apply_launches_again_an_application_that_never_came(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory)
            for pending in controller._pending.values(): pending['created']-=121
            controller.swap_draft('d1',0,0,1);controller.apply_drafts()
            self.assertEqual(backend.launches,['app','app'])

    def test_apply_of_a_hidden_space_keeps_its_launch(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory)
            controller.switch_space('d1',1)
            controller.swap_draft('d1',0,0,1);controller.apply_drafts([('d1',0)])
            self.assertEqual(([k for k in controller._pending],backend.launches),([('d1',0,0)],['app']))

    def test_opening_tiles_of_a_draft_are_those_that_wait_after_apply(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory,2)
            opening=lambda:controller.opening_slots('d1',0,controller.draft('d1',0).profile)
            self.assertEqual(opening(),{1,2})
            controller.swap_draft('d1',0,0,1);self.assertEqual(opening(),{0,2})
            controller.set_assignment('d1',0,2,None);self.assertEqual(opening(),{0})
            controller.set_assignment('d1',0,2,Assignment('other'));self.assertEqual(opening(),{0})
            self.assertEqual(controller.opening_slots('d1',1,controller.draft('d1',0).profile),set())
            controller.apply_drafts()
            self.assertEqual({k[2] for k,p in controller._pending.items() if p['app_id']=='app'},{0})

    def test_the_launch_signature_follows_the_launches(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory)
            self.assertEqual(controller.launch_signature('d1',0),((1,'app'),))
            self.assertEqual(controller.launch_signature('d1',1),())
            for pending in controller._pending.values(): pending['created']-=121
            self.assertEqual(controller.launch_signature('d1',0),())
            for pending in controller._pending.values(): pending['created']+=121
            self.arrive(backend,controller)
            self.assertEqual(controller.launch_signature('d1',0),())

    def test_the_preview_does_not_count_launches_in_progress(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory)
            controller.templates=[LayoutTemplate('t','T','2x2',assignments=[
                Assignment('app'),Assignment('note'),Assignment('other'),Assignment('gone')])]
            counts=lambda space=0:{k:controller.preview_template('t','d1',space)[k] for k in ('reuse','open','unavailable')}
            self.assertEqual(counts(),dict(reuse=1,open=1,unavailable=1))
            # Not for another space, nor for a launch that Restore starts again.
            self.assertEqual(counts(1)['open'],2)
            controller.templates[0].assignments[3]=Assignment('app')
            self.assertEqual(counts()['open'],2)
            for pending in controller._pending.values(): pending['created']-=121
            self.assertEqual(counts()['open'],3)
            for pending in controller._pending.values(): pending['created']+=121
            launched=len(backend.launches);planned=counts()['open']
            controller.restore_template('t','d1',0)
            self.assertEqual(len(backend.launches)-launched,planned)

    def test_a_layout_restored_twice_launches_once(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory)
            layout=SpaceProfile('d1',0,'2x2',assignments=[Assignment('app'),Assignment('note'),Assignment('other')])
            for _ in range(2): controller.restore_profile(layout)
            self.assertEqual(backend.launches,['app','other'])
            self.arrive(backend,controller);self.arrive(backend,controller,21,'other')
            self.assertEqual((self.tiles(controller),controller._pending),([('app',20),('note',1),('other',21)],{}))


class CrossDisplayGuideTests(unittest.TestCase):
    def test_the_guide_shows_what_the_drop_does(self):
        for assignments,aimed,label,shown in (
                ([Assignment('note',2),Assignment('app',None,True)],1,'Move here',1),
                ([Assignment('note',2),Assignment('app',None,True)],0,'Move here',1),
                ([Assignment('note',2)],0,'Insert',None),
                ([Assignment('note',2),Assignment('other',None,True)],1,'Insert',None),
                ([],None,'Insert',None)):
            with self.subTest(label=label,aimed=aimed),tempfile.TemporaryDirectory() as directory:
                displays=[Display(f'd{i+1}',f'D{i+1}',Rect(1920*i,0,1920,1080),primary=not i) for i in range(2)]
                windows=[record(1,'app','d2')]+([record(2,'note')] if assignments else [])
                backend=FakeBackend(displays,windows,[ApplicationRef('app','App')]);backend.auto_launch=False
                controller=Controller(backend,Repository(directory))
                controller.profiles[('d1',0)]=SpaceProfile('d1',0,assignments=deepcopy(assignments))
                controller.start()
                rects=controller.resolved_rects('d1',0)
                aim=rects[aimed] if aimed is not None else Rect(100,100,800,600)
                held=backend.windows[1].rect
                backend.cursor=(held.x+held.width//2,held.y+20)
                controller._handle_event({'type':'move_start','hwnd':1})
                backend.cursor=(aim.x+aim.width//2,aim.y+aim.height//2)
                backend.windows[1]=replace(backend.windows[1],rect=Rect(aim.x+5,aim.y+5,640,480),display_id='d1')
                controller._handle_event({'type':'location','hwnd':1})
                guide=controller.drag_guide
                self.assertEqual((guide[0],guide[2]),('d1',label))
                if shown is not None: self.assertEqual(guide[1],rects[shown])
                elif rects: self.assertEqual((guide[1].x,guide[1].right),(min(r.x for r in rects),max(r.right for r in rects)))
                else: self.assertEqual(guide[1],displays[0].work_area)
                controller._handle_event({'type':'move_end','hwnd':1});controller.refresh()
                held=next(i for i,a in enumerate(controller.profile('d1',0).assignments) if a and a.window_id==1)
                self.assertEqual(held,shown if shown is not None else len(assignments))


class PinnedCardTests(unittest.TestCase):
    def make(self, directory, windows, assignments, displays=1):
        shown=[Display(f'd{i+1}',f'D{i+1}',Rect(1920*i,0,1920,1080),primary=not i) for i in range(displays)]
        backend=FakeBackend(shown,windows,[ApplicationRef('chrome','Chrome'),ApplicationRef('notepad','Notepad')])
        controller=Controller(backend,Repository(directory))
        controller.profiles[('d1',0)]=SpaceProfile('d1',0,assignments=assignments)
        controller.start()
        return backend,controller

    def states(self, controller):
        return [(s['index'],s['state']) for s in controller.reserved_slots() if s['display_id']=='d1']

    def test_a_click_opens_only_its_tile(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory,[],[Assignment(a,None,True) for a in ('chrome','notepad','chrome')])
            self.assertEqual(backend.launches,[])
            controller.activate_reserved('d1',0,2)
            self.assertEqual(backend.launches,['chrome'])
            controller.refresh()
            assignments=controller.profile('d1',0).assignments
            self.assertEqual([bool(a.window_id) for a in assignments],[False,False,True])
            self.assertEqual(self.states(controller),[(0,'NO WINDOW'),(1,'CLOSED')])

    def test_restoring_a_minimized_or_floating_window_opens_nothing(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory,[record(1,'chrome')],[Assignment('chrome',None,True),Assignment('notepad',None,True)])
            backend.minimize(1);controller.refresh()
            self.assertEqual(self.states(controller),[(0,'MINIMIZED'),(1,'CLOSED')])
            controller.activate_reserved('d1',0,0);controller.refresh()
            self.assertEqual((backend.launches,backend.windows[1].state),([],'normal'))
            controller.toggle_float(1)
            self.assertEqual(self.states(controller),[(0,'FLOATING'),(1,'CLOSED')])
            controller.activate_reserved('d1',0,0);controller.refresh()
            self.assertEqual(backend.launches,[])
            self.assertEqual(self.states(controller),[(1,'CLOSED')])

    def test_a_click_on_the_card_of_a_cleared_tile_does_nothing(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory,[],[None,Assignment('chrome',None,True)])
            undo=controller.history.undo_count
            for index in (0,5): controller.activate_reserved('d1',0,index)
            self.assertEqual((backend.launches,controller.history.undo_count),([],undo))

    def test_open_elsewhere_on_another_display_opens_one_window_here(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory,[record(1,'chrome','d2')],
                [Assignment('chrome',None,True),Assignment('notepad',None,True)],displays=2)
            self.assertEqual(self.states(controller),[(0,'OPEN ELSEWHERE'),(1,'CLOSED')])
            controller.activate_reserved('d1',0,0);controller.refresh()
            self.assertEqual(backend.launches,['chrome'])
            self.assertNotIn(controller.profile('d1',0).assignments[0].window_id,(None,1))
            self.assertEqual(backend.windows[1].display_id,'d2')

    def test_a_window_of_another_space_is_shown_by_one_click_in_the_clicked_tile(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory,[record(1,'chrome')],[])
            controller.profiles[('d1',1)]=SpaceProfile('d1',1)
            controller.active_spaces['d1']=0
            controller.switch_space('d1',1);controller.refresh(auto=False)
            self.assertEqual(backend.windows[1].state,'minimized')
            controller.profile('d1',1).assignments=[Assignment('chrome',None,True),Assignment('chrome',None,True)]
            self.assertEqual(self.states(controller),[(0,'OPEN ELSEWHERE'),(1,'OPEN ELSEWHERE')])
            controller.activate_reserved('d1',1,1);controller.refresh()
            self.assertEqual(backend.launches,[])
            self.assertEqual([a.window_id for a in controller.profile('d1',1).assignments],[None,1])
            self.assertEqual(backend.windows[1].state,'normal')

    def test_restart_serves_the_pins_of_the_active_space_first(self):
        for count,expected in ((0,[None]),(1,[1]),(2,[1,2])):
            with self.subTest(count=count),tempfile.TemporaryDirectory() as directory:
                Repository(directory).save_layouts([],{('d1',0):SpaceProfile('d1',0,assignments=[
                    Assignment('chrome'),Assignment('chrome',None,True)])})
                display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
                backend=FakeBackend([display],[record(i,'chrome') for i in range(1,count+1)],[ApplicationRef('chrome','Chrome')])
                controller=Controller(backend,Repository(directory));controller.start()
                assignments=[a for a in controller.profile('d1',0).assignments if a]
                pin=next(a for a in assignments if a.pinned)
                self.assertEqual(pin.window_id,1 if count else None)
                self.assertEqual(sorted([a.window_id for a in assignments],key=lambda v:v or 0),expected)

    def test_restart_pin_of_a_hidden_space_takes_nothing(self):
        with tempfile.TemporaryDirectory() as directory:
            Repository(directory).save_layouts([],{
                ('d1',0):SpaceProfile('d1',0,assignments=[Assignment('chrome')]),
                ('d1',1):SpaceProfile('d1',1,assignments=[Assignment('chrome',None,True)])})
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1,'chrome')],[ApplicationRef('chrome','Chrome')])
            controller=Controller(backend,Repository(directory));controller.start()
            self.assertEqual(controller.profile('d1',0).assignments[0].window_id,1)
            self.assertIsNone(controller.profile('d1',1).assignments[0].window_id)

    def test_restart_keeps_a_window_for_the_pending_launch_of_a_pin(self):
        with tempfile.TemporaryDirectory() as directory:
            repository=Repository(directory)
            repository.save_layouts([],{('d1',0):SpaceProfile('d1',0,assignments=[
                Assignment('chrome',None,True),Assignment('chrome')])})
            repository.save_session([dict(display_id='d1',space=0,index=0,app_id='chrome',created_utc=time.time())],{'d1':0})
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1,'chrome')],[ApplicationRef('chrome','Chrome')])
            controller=Controller(backend,Repository(directory));controller.start()
            self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments if a],[1])
            self.assertFalse(controller._pending)


class ForcedResizeTests(unittest.TestCase):
    def test_tiles_forced_below_their_minimum_can_still_be_resized(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(i) for i in range(1,5)],[])
            for i in range(1,5): backend.minimums[i]=(1200,700)
            controller=Controller(backend,Repository(directory));controller.start()
            before=backend.windows[1].rect
            after=Rect(before.x,before.y,before.width+150,before.height)
            controller._native_resize(1,before,after,None)
            tiles=controller.profile('d1',0).resize_tiles
            self.assertTrue(tiles)
            self.assertGreater(tiles[0].width,.5)


class SmoothDragTests(unittest.TestCase):
    def make(self, directory):
        display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
        backend=FakeBackend([display],[record(1),record(2,'other')],[])
        controller=Controller(backend,Repository(directory));controller.start()
        return controller,backend

    def test_drag_start_does_not_rescan_the_desktop(self):
        from unittest.mock import Mock
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            backend.discover_windows=Mock(side_effect=AssertionError('No desktop scan at drag start'))
            controller._handle_event({'type':'move_start','hwnd':1})
            self.assertIn(1,controller._interacting)

    def test_a_window_growing_during_a_move_is_still_a_move(self):
        from dataclasses import replace
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            backend.gesture_kind=lambda hwnd:'move'
            guides=[];changes=[]
            controller.subscribe_guides(lambda:guides.append(1));controller.subscribe(lambda:changes.append(1))
            controller._handle_event({'type':'move_start','hwnd':1})
            # The application enforces its minimum size as the move starts.
            target=backend.windows[2].rect
            backend.windows[1]=replace(backend.windows[1],rect=Rect(target.x+20,target.y+10,target.width+300,target.height))
            controller._preview_native_drag(1)
            self.assertFalse(controller.preview_rectangles)
            self.assertTrue(controller.drag_guide[2].startswith('Swap'))
            self.assertTrue(guides);self.assertFalse(changes)
            controller._handle_event({'type':'move_end','hwnd':1})
            self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments],[2,1])
            self.assertFalse(controller.profile('d1',0).resize_tiles)

    def test_location_events_are_coalesced_per_window(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            while not controller._queue.empty(): controller._queue.get_nowait()
            for i in range(50): controller._enqueue_event({'type':'location','hwnd':1,'n':i})
            controller._enqueue_event({'type':'location','hwnd':2,'n':0})
            self.assertEqual(controller._queue.qsize(),2)
            self.assertEqual(controller._pending_locations[1]['n'],49)

    def test_every_move_reaches_the_palette_before_the_queue(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            moved=[];controller.subscribe_follow(moved.append)
            for i in range(3): controller._enqueue_event({'type':'location','hwnd':1,'n':i})
            controller._enqueue_event({'type':'title','hwnd':1})
            self.assertEqual(moved,[1,1,1])


class FloatCenteringTests(unittest.TestCase):
    """Windows that stop being tiled join one centred cascade per display."""
    AREA=Rect(0,0,1920,1080)

    def make(self,directory,count=4,displays=None,windows=None):
        displays=displays or [Display('d1','D',self.AREA,primary=True)]
        backend=FakeBackend(displays,windows or [record(h,f'app{h}') for h in range(1,count+1)],[])
        controller=Controller(backend,Repository(directory));controller.start()
        return controller,backend

    def move(self,controller,backend,hwnd,rect=None):
        controller._handle_event({'type':'move_start','hwnd':hwnd})
        if rect:
            backend.windows[hwnd]=replace(backend.windows[hwnd],rect=rect)
            controller._handle_event({'type':'location','hwnd':hwnd})
        controller._handle_event({'type':'move_end','hwnd':hwnd})

    def test_a_window_made_floating_takes_its_share_of_the_work_area_centred(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory,2)
            controller.toggle_float(2)
            self.assertEqual(backend.windows[2].rect,Rect(384,216,1152,648))

    def test_two_floating_windows_cascade_around_the_centre(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller.toggle_float(2);controller.toggle_float(3)
            first,second=backend.windows[2].rect,backend.windows[3].rect
            self.assertEqual((first.width,first.height),(1152,648))
            self.assertEqual((second.width,second.height),(1152,648))
            self.assertEqual((second.x-first.x,second.y-first.y),(40,40))
            self.assertEqual(((first.x+second.right)//2,(first.y+second.bottom)//2),(960,540))
            self.assertEqual(controller._cascade,{(None,'d1'):[2,3]})

    def test_the_largest_minimum_size_of_the_group_is_the_size_of_all(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller.toggle_float(2)
            backend.minimums[3]=(1400,500)
            controller.toggle_float(3)
            for hwnd in (2,3):
                rect=backend.windows[hwnd].rect
                self.assertEqual((rect.width,rect.height),(1400,648))
            # Never larger than the work area.
            backend.minimums[4]=(3000,2000)
            controller.toggle_float(4)
            self.assertEqual({backend.windows[h].rect for h in (2,3,4)},{self.AREA})

    def test_a_cascade_reaching_the_edge_starts_again_inside_the_work_area(self):
        rects=Controller._cascade_rects(self.AREA,14)
        self.assertEqual(len(set(rects)),14)
        self.assertEqual((rects[11].x-rects[0].x,rects[11].y),(20,rects[0].y))
        for rect in rects:
            self.assertTrue(rect.x>=0 and rect.y>=0 and rect.right<=1920 and rect.bottom<=1080)

    def test_floating_after_a_restart_does_not_keep_the_size_of_the_tile(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory,2)
            tile=backend.windows[2].rect
            resumed=Controller(backend,Repository(directory));resumed.start()
            self.assertEqual(backend.windows[2].rect,tile)
            resumed.toggle_float(2)
            self.assertEqual(backend.windows[2].rect,Rect(384,216,1152,648))

    def test_an_application_excluded_after_a_restart_leaves_its_tile_for_the_cascade(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory,3)
            resumed=Controller(backend,Repository(directory));resumed.start()
            tile=backend.windows[2].rect
            resumed.toggle_float(3)
            resumed.update_settings(replace(resumed.settings,excluded_apps=['app2']))
            rect=backend.windows[2].rect
            self.assertNotEqual(rect,tile)
            self.assertEqual(resumed._cascade,{(None,'d1'):[3,2]})
            self.assertEqual((rect.x-backend.windows[3].rect.x,rect.y-backend.windows[3].rect.y),(40,40))
            self.assertEqual((rect.width,rect.height),(1152,648))
            self.assertEqual([a.window_id if a else None for a in resumed.profile('d1',0).assignments if a and a.window_id],[1])
            # Not taken back by the slot guard.
            resumed._guard_slots()
            self.assertEqual(backend.windows[2].rect,rect)

    def test_a_floating_window_moved_by_hand_leaves_the_cascade(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller.toggle_float(2)
            # A click on its title bar moves nothing: it stays.
            self.move(controller,backend,2)
            self.assertEqual(controller._cascade,{(None,'d1'):[2]})
            self.move(controller,backend,2,Rect(100,100,500,300))
            self.assertEqual(controller._cascade,{})
            controller.toggle_float(3)
            self.assertEqual(backend.windows[3].rect,Rect(384,216,1152,648))
            self.assertEqual(backend.windows[2].rect,Rect(100,100,500,300))

    def test_a_floating_window_resized_by_hand_leaves_the_cascade(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller.toggle_float(2)
            rect=backend.windows[2].rect
            controller._handle_event({'type':'resize_start','hwnd':2})
            backend.windows[2]=replace(backend.windows[2],rect=Rect(rect.x,rect.y,rect.width-200,rect.height))
            controller._handle_event({'type':'resize_end','hwnd':2})
            self.assertEqual(controller._cascade,{})

    def test_placing_the_cascade_is_not_a_move_by_the_user(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller.toggle_float(2);controller.toggle_float(3)
            # The location events of the placement, once handled.
            for hwnd in (2,3): controller._handle_event({'type':'location','hwnd':hwnd})
            self.assertEqual(controller._cascade,{(None,'d1'):[2,3]})
            self.assertFalse(controller._interacting);self.assertFalse(controller._free_moving)
            self.assertGreater(controller._suppress_events_until,time.monotonic())

    def test_each_display_has_its_own_cascade(self):
        with tempfile.TemporaryDirectory() as directory:
            displays=[Display('d1','D1',self.AREA,primary=True),Display('d2','D2',Rect(1920,0,1280,1024))]
            windows=[record(h,f'app{h}') for h in (1,2,3)]+[replace(record(h,f'app{h}','d2'),rect=Rect(2000+h,50,640,480)) for h in (4,5,6)]
            controller,backend=self.make(directory,displays=displays,windows=windows)
            controller.toggle_float(2);controller.toggle_float(5);controller.toggle_float(6)
            self.assertEqual(controller._cascade,{(None,'d1'):[2],(None,'d2'):[5,6]})
            self.assertEqual(backend.windows[2].rect,Rect(384,216,1152,648))
            first,second=backend.windows[5].rect,backend.windows[6].rect
            self.assertEqual((first.width,first.height,second.width,second.height),(768,614,768,614))
            self.assertEqual((second.x-first.x,second.y-first.y),(40,40))
            self.assertEqual(((first.x+second.right)//2,(first.y+second.bottom)//2),(1920+640,512))

    def test_a_window_tiled_again_leaves_the_cascade(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller.toggle_float(2);controller.toggle_float(3)
            kept=backend.windows[3].rect
            controller.toggle_float(2)
            self.assertEqual(controller._cascade,{(None,'d1'):[3]})
            self.assertIn(2,[a.window_id for a in controller.profile('d1',0).assignments if a])
            # The one left is not moved; the next closes the cascade up.
            self.assertEqual(backend.windows[3].rect,kept)
            controller.toggle_float(4)
            self.assertEqual((backend.windows[4].rect.x-backend.windows[3].rect.x,backend.windows[3].rect.x),(40,364))

    def test_a_closed_window_leaves_the_cascade(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller.toggle_float(2)
            del backend.windows[2];controller.refresh()
            self.assertEqual(controller._cascade,{})

    def test_the_styles_from_before_tiling_come_back_with_the_cascade(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory,2)
            backend.force_resizable(2)
            controller.toggle_float(2)
            self.assertEqual(backend.styles[2],0)

    def test_a_window_without_a_resizable_frame_keeps_its_size(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            original=controller._originals[2][1]['rect']
            backend.force_resizable(2)
            controller.toggle_float(2)
            rect=backend.windows[2].rect
            # Its size from before tiling, at the place of the cascade.
            self.assertEqual((rect.x,rect.y,rect.width,rect.height),(384,216,original[2],original[3]))
            # Moved with the cascade, never resized.
            controller.toggle_float(3)
            rect,other=backend.windows[2].rect,backend.windows[3].rect
            self.assertEqual((rect.width,rect.height),(original[2],original[3]))
            self.assertEqual((other.x-rect.x,other.y-rect.y,other.width,other.height),(40,40,1152,648))
            self.assertEqual(controller._cascade,{(None,'d1'):[2,3]})

    def test_a_member_moved_without_a_move_loop_leaves_the_cascade(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller.toggle_float(2)
            # A snap (Win+Arrow): only its new location is told.
            snapped=Rect(0,0,960,1080)
            backend.windows[2]=replace(backend.windows[2],rect=snapped)
            controller._handle_event({'type':'location','hwnd':2})
            controller.toggle_float(3)
            self.assertEqual(backend.windows[2].rect,snapped)
            self.assertEqual(controller._cascade,{(None,'d1'):[3]})
            self.assertEqual(backend.windows[3].rect,Rect(384,216,1152,648))

    def test_a_member_moved_to_another_display_leaves_the_cascade(self):
        with tempfile.TemporaryDirectory() as directory:
            displays=[Display('d1','D1',self.AREA,primary=True),Display('d2','D2',Rect(1920,0,1280,1024))]
            controller,backend=self.make(directory,displays=displays)
            controller.toggle_float(2)
            # Win+Shift+Arrow: same size, the other display, no move loop.
            moved=replace(backend.windows[2].rect,x=1920+64)
            backend.windows[2]=replace(backend.windows[2],rect=moved,display_id='d2')
            controller.refresh()
            controller.toggle_float(3)
            self.assertEqual(backend.windows[2].rect,moved)
            self.assertEqual(backend.windows[2].display_id,'d2')
            self.assertEqual(controller._cascade,{(None,'d1'):[3]})

    def test_a_member_maximized_meanwhile_is_left_maximized(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller.toggle_float(2)
            # The state held is out of date: no rescan since.
            backend.windows[2]=replace(backend.windows[2],state='maximized')
            controller.toggle_float(3)
            self.assertEqual(backend.windows[2].state,'maximized')
            self.assertEqual(controller._cascade,{(None,'d1'):[3]})

    def test_undo_takes_a_window_tiled_again_out_of_the_cascade(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller.toggle_float(3)
            tile=backend.windows[2].rect
            controller.toggle_float(2)
            controller.undo()
            self.assertNotIn(2,controller._floating)
            self.assertEqual(controller._cascade,{(None,'d1'):[3]})
            self.assertNotIn(2,controller._cascade_given)
            self.assertEqual(backend.windows[2].rect,tile)
            # The next one does not take the window tiled again off its tile.
            controller.toggle_float(4)
            self.assertIn(2,controller._tile_rects)
            self.assertEqual(backend.windows[2].rect,controller._tile_rects[2][1])
            self.assertFalse(controller._in_cascade(2))
            # 3, put back by the undo where it floated alone, is not covered.
            self.assertNotEqual((backend.windows[4].rect.x,backend.windows[4].rect.y),(backend.windows[3].rect.x,backend.windows[3].rect.y))

    def test_a_window_floating_again_by_undo_is_not_stacked_on(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller.toggle_float(2)
            alone=backend.windows[2].rect
            controller.toggle_float(2)
            controller.undo()
            self.assertEqual(backend.windows[2].rect,alone)
            self.assertEqual(controller._cascade,{})
            controller.toggle_float(3)
            rect=backend.windows[3].rect
            self.assertNotEqual((rect.x,rect.y),(alone.x,alone.y))
            self.assertEqual(backend.windows[2].rect,alone)

    def test_a_minimized_member_is_not_stacked_on(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller.toggle_float(2);controller.toggle_float(3)
            kept=backend.windows[2].rect
            backend.minimize(2)
            before=len(backend.operations)
            controller.toggle_float(4)
            # Left minimized, out of the cascade; its place stays its own.
            self.assertEqual(backend.windows[2].state,'minimized')
            self.assertFalse([o for o in backend.operations[before:] if o[1]==2])
            self.assertEqual(controller._cascade,{(None,'d1'):[3,4]})
            backend.show(2)
            self.assertEqual(backend.windows[2].rect,kept)
            for hwnd in (3,4):
                rect=backend.windows[hwnd].rect
                self.assertNotEqual((rect.x,rect.y),(kept.x,kept.y))
            self.assertEqual((backend.windows[4].rect.x-backend.windows[3].rect.x),40)

    def test_an_excluded_window_on_another_desktop_is_still_restored(self):
        with tempfile.TemporaryDirectory() as directory:
            displays=[Display('d1@desktop:first','D',self.AREA,primary=True)]
            windows=[record(h,f'app{h}','d1@desktop:first') for h in (1,2,3)]
            controller,backend=self.make(directory,displays=displays,windows=windows)
            tile=backend.windows[2].rect
            backend.force_resizable(3)
            # The user is now on another desktop: 2 and 3 stayed on the first.
            backend.displays=[Display('d1@desktop:second','D',self.AREA,primary=True)]
            backend.windows[1]=replace(backend.windows[1],display_id='d1@desktop:second')
            controller.refresh()
            before=len(backend.operations)
            controller.update_settings(replace(controller.settings,excluded_apps=['app2','app3']))
            self.assertIn(('restore',2),backend.operations[before:])
            self.assertEqual(backend.windows[2].rect,Rect(364,196,1152,648))
            self.assertNotEqual(backend.windows[2].rect,tile)
            self.assertEqual(backend.styles[3],0)
            self.assertEqual(controller._cascade,{('first','d1@desktop:first'):[2,3]})

    def test_a_window_on_an_unknown_display_gets_its_state_from_before_tiling(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory,3)
            original=Rect(*controller._originals[2][1]['rect'])
            backend.windows[2]=replace(backend.windows[2],display_id='gone')
            controller.refresh()
            controller.update_settings(replace(controller.settings,excluded_apps=['app2']))
            self.assertEqual(backend.windows[2].rect,original)
            self.assertEqual(controller._cascade,{})
            # Refused: reported.
            backend.windows[3]=replace(backend.windows[3],display_id='gone')
            controller.refresh();backend.failures.add(3)
            self.assertEqual(controller._place_floating([3]),[3])

    def test_a_member_that_never_lands_exactly_is_not_placed_again(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            # 2 snaps to the size of its cells, like a terminal.
            def snap(result=None):
                rect=backend.windows[2].rect
                backend.windows[2]=replace(backend.windows[2],rect=replace(rect,width=rect.width-rect.width%7))
                return result
            restore_at,place_result=backend.restore_at,backend.place_result
            backend.restore_at=lambda *a: snap(restore_at(*a))
            backend.place_result=lambda *a,**k: snap(place_result(*a,**k))
            controller.toggle_float(2);controller.toggle_float(3)
            landed=backend.windows[2].rect
            self.assertNotEqual(landed.width,1152)
            self.move(controller,backend,3,Rect(10,10,500,300))
            before=len(backend.operations)
            # Two members as before: 2 is asked for the same place.
            controller.toggle_float(4)
            self.assertEqual(controller._cascade,{(None,'d1'):[2,4]})
            self.assertFalse([o for o in backend.operations[before:] if o[1]==2])
            self.assertEqual(backend.windows[2].rect,landed)

    def test_a_member_a_pixel_off_stays_in_the_cascade(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller.toggle_float(2)
            rect=backend.windows[2].rect
            backend.windows[2]=replace(backend.windows[2],rect=replace(rect,x=rect.x+1,height=rect.height-2))
            controller.toggle_float(3)
            self.assertEqual(controller._cascade,{(None,'d1'):[2,3]})
            self.assertEqual(backend.windows[3].rect.x-backend.windows[2].rect.x,40)

    def test_the_surfaces_are_realigned_after_a_cascade_placement(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            backend.realigned.clear()
            controller.toggle_float(2)
            self.assertEqual(backend.realigned,[2])
            # The member moved to keep the cascade centred, and the new one.
            controller.toggle_float(3)
            self.assertEqual(backend.realigned,[2,2,3])
            # Off their tile, the beat no longer covers them.
            backend.realigned.clear();controller._last_realign=0.0
            controller._realign_surfaces()
            self.assertEqual(set(backend.realigned),{1,4})

    def test_the_step_of_the_cascade_follows_the_scale_of_the_display(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory,displays=[Display('d1','D',self.AREA,144,True)])
            controller.toggle_float(2);controller.toggle_float(3)
            first,second=backend.windows[2].rect,backend.windows[3].rect
            self.assertEqual((second.x-first.x,second.y-first.y),(60,60))

    def test_a_maximized_window_excluded_is_not_shrunk_into_the_cascade(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory,3)
            backend.maximize(2)
            controller.update_settings(replace(controller.settings,excluded_apps=['app2']))
            self.assertEqual(controller._cascade,{})
            self.assertEqual(backend.windows[2].rect,Rect(*controller._originals[2][1]['rect']))

    def test_a_desktop_switch_forgets_the_moves_under_way(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller.toggle_float(2)
            controller._handle_event({'type':'move_start','hwnd':2})
            self.assertIn(2,controller._free_origins)
            backend.desktop_id='second';controller.refresh()
            self.assertFalse(controller._free_moving);self.assertFalse(controller._free_origins)

    def test_a_window_taken_out_of_a_draft_leaves_its_tile_for_the_cascade(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory,3)
            tile=backend.windows[3].rect
            profile=deepcopy(controller.profile('d1',0))
            index=next(i for i,a in enumerate(profile.assignments) if a and a.window_id==3)
            profile.assignments[index]=None
            controller.set_draft_profile('d1',0,profile)
            controller.apply_drafts()
            self.assertIn(3,controller._floating)
            self.assertNotEqual(backend.windows[3].rect,tile)
            self.assertEqual(controller._cascade,{(None,'d1'):[3]})


class FloatingMoveTests(unittest.TestCase):
    def test_moving_a_floating_window_is_not_a_drop_and_it_returns_to_its_tile(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(i) for i in range(1,7)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            tile=backend.windows[2].rect
            controller.toggle_float(2)
            controller._handle_event({'type':'move_start','hwnd':2})
            self.assertNotIn(2,controller._interacting)
            backend.windows[2]=backend.windows[2].__class__(**{**backend.windows[2].__dict__,'rect':Rect(1400,700,500,300)})
            controller._handle_event({'type':'location','hwnd':2})
            self.assertIsNone(controller.drag_guide)
            controller._handle_event({'type':'move_end','hwnd':2})
            self.assertEqual([a.window_id if a else None for a in controller.profile('d1',0).assignments],[1,None,3,4,5,6])
            controller.toggle_float(2)
            self.assertEqual(backend.windows[2].rect,tile)


class HiddenCloseTests(unittest.TestCase):
    def test_a_window_hidden_before_it_closes_shrinks_the_grid(self):
        # Electron apps (Bruno) hide their window, then destroy it.
        from dataclasses import replace
        from smartgrid.core.geometry import effective_layout
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(h,f'app{h}') for h in range(1,16)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            for assignment in controller.profile('d1',0).assignments:
                assignment.pinned=True
            backend.add_window('bruno',hwnd=99);controller.refresh(auto=True)
            self.assertEqual(effective_layout(controller.profile('d1',0),runtime=True)[0],'4x4')
            backend.windows[99]=replace(backend.windows[99],eligible=False);controller.refresh(auto=True)
            backend.remove_window(99);controller.refresh(auto=True)
            self.assertEqual(effective_layout(controller.profile('d1',0),runtime=True)[0],'5x3')
            self.assertEqual(backend.windows[15].rect,controller.resolved_rects('d1',0)[14])


class FreeMoveTests(unittest.TestCase):
    def test_moving_a_floating_window_rescans_only_at_release(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1),record(2)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            controller.toggle_float(2)
            scans=[];discover=backend.discover_windows
            backend.discover_windows=lambda: scans.append(1) or discover()
            controller._handle_event({'type':'move_start','hwnd':2})
            controller._last_reconcile=0.0
            controller._handle_event({'type':'location','hwnd':2})
            self.assertFalse(scans)
            controller._handle_event({'type':'move_end','hwnd':2})
            self.assertTrue(scans);self.assertFalse(controller._free_moving)


class NativeMovementTests(unittest.TestCase):
    def test_windows_jump_to_their_tile_even_with_a_retired_animation_setting(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1),record(2)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            controller.settings.window_animations=True
            calls=[];place=backend.place
            backend.place=lambda hwnd,rect,**kwargs: calls.append(kwargs) or place(hwnd,rect,**kwargs)
            controller.arrange('d1')
            self.assertTrue(calls)
            self.assertFalse(any(c.get('animate') for c in calls))


class LiveMaximizeTests(unittest.TestCase):
    def test_a_window_maximized_since_the_last_scan_is_not_restored(self):
        from dataclasses import replace
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1),record(2)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            backend.windows[1]=replace(backend.windows[1],state='maximized')
            backend.operations.clear()
            controller._reflow_all(include_new=True)
            self.assertEqual(backend.windows[1].state,'maximized')
            self.assertFalse(backend.operations)

    def test_a_window_maximized_during_an_arrangement_is_not_restored(self):
        from dataclasses import replace
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1),record(2),record(3)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            place=backend.place_result
            def placing(hwnd,rect,*args,**kwargs):
                # The user maximizes window 3 and minimizes window 2 while 1 is placed.
                if hwnd==1:
                    backend.windows[3]=replace(backend.windows[3],state='maximized')
                    backend.windows[2]=replace(backend.windows[2],state='minimized')
                return place(hwnd,rect,*args,**kwargs)
            backend.place_result=placing
            controller.profile('d1',0).resize_tiles=[]
            for hwnd in (1,2,3): backend.windows[hwnd]=replace(backend.windows[hwnd],rect=Rect(0,0,10,10))
            controller.refresh(auto=False)
            controller._reflow_all(include_new=True)
            self.assertEqual(backend.windows[3].state,'maximized')
            self.assertEqual(backend.windows[2].state,'minimized')


class EarlyCardTests(unittest.TestCase):
    def test_pinned_cards_are_known_before_the_windows_are_placed(self):
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(h,f'app{h}') for h in (1,2,3)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            for assignment in controller.profile('d1',0).assignments:
                assignment.pinned=True
            seen=[];place=backend.place_result
            controller.subscribe_layout(lambda: seen.append([s['state'] for s in controller.reserved_slots()]))
            backend.place_result=lambda *a,**k: (seen.append('place'),place(*a,**k))[1]
            backend.minimize(2);controller.refresh(auto=True)
            self.assertEqual(seen[0],['MINIMIZED'])


class PlacementGhostTests(unittest.TestCase):
    def test_a_dropped_window_glides_from_where_it_was_released(self):
        from dataclasses import replace
        with tempfile.TemporaryDirectory() as directory:
            display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
            backend=FakeBackend([display],[record(1),record(2)],[])
            controller=Controller(backend,Repository(directory));controller.start()
            profile=controller.profile('d1',0)
            tiles={a.window_id:r for a,r in zip(profile.assignments,controller.resolved_rects('d1',0))}
            released=Rect(1200,300,640,480)
            backend.windows[1]=replace(backend.windows[1],rect=released)
            controller.refresh(auto=False)
            guides=[];controller.subscribe_guides(lambda: guides.append(1))
            profile.assignments.reverse();controller._apply_profile(profile)
            starts={event[5]:event[1] for event in controller.motion_events}
            self.assertEqual(starts[1],released)
            self.assertEqual(starts[2],tiles[2])
            self.assertTrue(guides)


class AtomicSaveTests(unittest.TestCase):
    def test_a_briefly_locked_file_is_saved_after_a_retry(self):
        from unittest import mock
        from smartgrid.storage import repository
        with tempfile.TemporaryDirectory() as directory:
            path=Path(directory)/'layouts.json'
            replace=repository.os.replace;calls=[]
            def locked(source,target):
                calls.append(1)
                if len(calls)<3: raise PermissionError(5,'Access is denied')
                replace(source,target)
            with mock.patch.object(repository.os,'replace',locked):
                repository.atomic_json(path,{'a':1})
            self.assertEqual(json.loads(path.read_text()),{'a':1})
            self.assertEqual(len(calls),3)
            self.assertEqual([p.name for p in Path(directory).iterdir()],['layouts.json'])


class SlotGuardTests(unittest.TestCase):
    def make(self, directory):
        from dataclasses import replace
        display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
        backend=FakeBackend([display],[record(1),record(2),record(3)],[])
        controller=Controller(backend,Repository(directory));controller.start()
        tile=controller._tile_rects[1][1]
        grow=lambda: backend.windows.__setitem__(1,replace(backend.windows[1],rect=Rect(tile.x,tile.y,tile.width+93,tile.height)))
        return controller,backend,tile,grow

    def test_a_window_growing_out_of_its_tile_is_clamped_back(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,tile,grow=self.make(directory)
            grow();controller._guard_slots()
            self.assertEqual(backend.windows[1].rect,tile)
            # At most every 0.22 s per window: no fight with a stubborn app.
            grow();controller._guard_slots()
            self.assertNotEqual(backend.windows[1].rect,tile)

    def test_the_guard_leaves_windows_alone_when_it_must(self):
        from dataclasses import replace
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,tile,grow=self.make(directory)
            cases=[('settings','force_resize',False),('interacting',None,None),('floating',None,None),('maximized',None,None)]
            for case,_,_ in cases:
                controller._guard_fixed.clear();grow()
                if case=='settings': controller.settings.force_resize=False
                if case=='interacting': controller._interacting.add(2)
                if case=='floating': controller._floating.add(1)
                if case=='maximized': backend.windows[1]=replace(backend.windows[1],state='maximized')
                controller._guard_slots()
                self.assertNotEqual(backend.windows[1].rect,tile,case)
                controller.settings.force_resize=True;controller._interacting.clear();controller._floating.discard(1)
                backend.windows[1]=replace(backend.windows[1],state='normal')

    def test_small_differences_are_tolerated(self):
        from dataclasses import replace
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,tile,grow=self.make(directory)
            nearly=Rect(tile.x,tile.y,tile.width+6,tile.height)
            backend.windows[1]=replace(backend.windows[1],rect=nearly)
            controller._guard_slots()
            self.assertEqual(backend.windows[1].rect,nearly)

    def test_a_move_event_clamps_at_once_and_a_stubborn_window_is_not_fought(self):
        import time as clock
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,tile,grow=self.make(directory)
            grow();controller._handle_event({'type':'location','hwnd':1})
            self.assertEqual(backend.windows[1].rect,tile)
            # A window that keeps growing back is then corrected at most every 0.22 s.
            now=clock.monotonic()
            controller._guard_fixed[1]=tuple(now-.1*i for i in range(8,0,-1))
            grow();controller._handle_event({'type':'location','hwnd':1})
            self.assertNotEqual(backend.windows[1].rect,tile)

    def test_a_move_is_clamped_before_the_queue_unless_the_runtime_is_busy(self):
        import threading
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,tile,grow=self.make(directory)
            grow();controller._enqueue_event({'type':'location','hwnd':1})
            self.assertEqual(backend.windows[1].rect,tile)
            # An arrangement (another thread holding the runtime) is never interrupted.
            controller._guard_fixed.clear();grow()
            held,release=threading.Event(),threading.Event()
            def arrangement():
                with controller._lock:
                    held.set();release.wait(5)
            worker=threading.Thread(target=arrangement);worker.start();held.wait(5)
            controller._enqueue_event({'type':'location','hwnd':2})
            controller._enqueue_event({'type':'location','hwnd':1})
            self.assertNotEqual(backend.windows[1].rect,tile)
            release.set();worker.join(5)
            self.assertIn(1,controller._pending_locations)

    def test_a_grabbed_window_is_never_clamped_before_its_gesture_is_handled(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,tile,grow=self.make(directory)
            # Windows reports the start of the drag, then moves; the runtime
            # has not handled the start yet.
            controller._enqueue_event({'type':'move_start','hwnd':1})
            grow();controller._enqueue_event({'type':'location','hwnd':1})
            controller._guard_slots()
            self.assertNotEqual(backend.windows[1].rect,tile)
            # Drag and drop and swap still work as before.
            controller._handle_event({'type':'move_start','hwnd':1})
            controller._enqueue_event({'type':'move_end','hwnd':1})
            self.assertTrue(controller._interacting)
            controller._guard_slots()
            self.assertNotEqual(backend.windows[1].rect,tile)

    def test_undo_is_not_reverted_by_the_guard(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,tile,grow=self.make(directory)
            before={h:backend.windows[h].rect for h in (1,2)}
            controller.history.push(controller._snapshot())
            profile=controller.profile('d1',0)
            profile.assignments[0],profile.assignments[1]=profile.assignments[1],profile.assignments[0]
            controller._apply_profile(profile)
            self.assertNotEqual(backend.windows[1].rect,before[1])
            controller.undo();controller._guard_fixed.clear();controller._guard_slots()
            self.assertEqual({h:backend.windows[h].rect for h in (1,2)},before)

    def swap_then_undo(self, directory, kind='swap mode', refuse=False, prepare=None, between=None):
        """Swap windows 1 and 2 (by a drop or in swap mode), then undo.
        refuse: no saved state is accepted during the undo, as for a window
        kept below its minimum size on Windows. prepare runs before the swap,
        between after it. Returns the controller, the backend, the
        assignments and rectangles before the swap, a reader of the current
        ones, and the windows restored or placed by the undo, in order."""
        from dataclasses import replace
        controller,backend,tile,grow=self.make(directory)
        if prepare:
            prepare(controller,backend)
        state=lambda: ([a.window_id for a in controller.profile('d1',0).assignments],
                       {h:backend.windows[h].rect for h in (1,2,3)})
        before=state()
        tiles=controller.resolved_rects('d1',0)
        if kind=='drop':
            backend.cursor=(tile.x+tile.width//2,tile.y+20)
            controller._handle_event({'type':'move_start','hwnd':1})
            backend.cursor=(tiles[1].x+tiles[1].width//2,tiles[1].y+tiles[1].height//2)
            backend.windows[1]=replace(backend.windows[1],rect=Rect(tiles[1].x+5,tiles[1].y+5,tile.width,tile.height))
            controller._handle_event({'type':'move_end','hwnd':1})
        else:
            backend.foreground_hwnd=1
            controller.begin_swap();controller.swap_direction('right');controller.finish_swap(True)
        self.assertEqual(state()[0],[2,1,3])
        self.assertEqual((backend.windows[2].rect,backend.windows[1].rect),(tiles[0],tiles[1]))
        if between:
            between(controller,backend)
        restore=backend.restore
        if refuse:
            backend.restore=lambda hwnd,snapshot: False
        done=len(backend.operations)
        try:
            controller.handle_action('undo')
        finally:
            backend.restore=restore
        moves=[(o[0],o[1]) for o in backend.operations[done:] if o[0] in ('restore','place')]
        return controller,backend,before,state,moves

    @staticmethod
    def restyle(controller, backend):
        # More than its position differs from the saved state of each window.
        for hwnd in (1,2):
            backend.styles[hwnd]=0x00040000

    def test_undo_of_a_swap_puts_the_windows_back_in_their_tiles(self):
        for kind in ('drop','swap mode'):
            with self.subTest(kind=kind),tempfile.TemporaryDirectory() as directory:
                controller,backend,before,state,moves=self.swap_then_undo(directory,kind)
                controller._guard_slots()
                self.assertEqual(state(),before)
                self.assertEqual(before[1],dict(zip((1,2,3),controller.resolved_rects('d1',0))))
                self.assertEqual({h:controller._tile_rects[h][1] for h in (1,2,3)},before[1])
                self.assertEqual(controller.status,'Arrangement restored.')

    def test_undo_of_a_swap_places_windows_that_refuse_their_saved_state(self):
        # The guard kept the tiles of the swap and returned the windows there.
        import time as clock
        def between(controller,backend):
            self.restyle(controller,backend)
            # The guard had given up on one and just clamped the other.
            controller._guard_released.add(2)
            controller._guard_fixed[1]=(clock.monotonic(),)
        for kind in ('drop','swap mode'):
            with self.subTest(kind=kind),tempfile.TemporaryDirectory() as directory:
                controller,backend,before,state,moves=self.swap_then_undo(directory,kind,refuse=True,between=between)
                self.assertEqual(sorted(moves),[('place',1),('place',2)])
                self.assertFalse(controller._guard_released or controller._guard_fixed)
                controller._guard_slots()
                self.assertEqual(state(),before)
                self.assertEqual({h:controller._tile_rects[h][1] for h in (1,2,3)},before[1])
                self.assertEqual(controller.status,'Arrangement restored.')

    def test_undo_moves_a_tiled_window_once(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,before,state,moves=self.swap_then_undo(directory)
            self.assertEqual(sorted(h for _,h in moves),[1,2])

    def test_undo_leaves_a_window_a_few_pixels_off_its_tile(self):
        from dataclasses import replace
        # A forced fit that ended short, before the swap as after it.
        def short(controller,backend):
            tile=controller._tile_rects[3][1]
            backend.windows[3]=replace(backend.windows[3],rect=replace(tile,width=tile.width-5))
            controller.refresh(auto=False)
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,before,state,moves=self.swap_then_undo(directory,prepare=short,between=short)
            self.assertEqual(sorted(h for _,h in moves),[1,2])
            self.assertEqual(state(),before)
            self.assertEqual(controller._tile_rects[3][1],controller.resolved_rects('d1',0)[2])

    def test_undo_falls_back_to_the_saved_state_when_the_tile_is_refused(self):
        def between(controller,backend):
            # Not forced, and now too large for its tile.
            controller.settings.force_resize=False
            backend.minimums[2]=(4000,4000)
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,before,state,moves=self.swap_then_undo(directory,'drop',between=between)
            self.assertIn(('restore',2),moves)
            self.assertNotIn(('place',2),moves)
            self.assertEqual(state(),before)
            self.assertEqual(controller.status,'Arrangement restored.')

    def test_undo_of_a_window_out_of_its_tile(self):
        from dataclasses import replace
        def prepare(controller,backend):
            # Window 2 overflows its tile, and the guard let it be.
            tile=controller._tile_rects[2][1]
            backend.windows[2]=replace(backend.windows[2],rect=replace(tile,width=tile.width+40))
            controller._guard_released.add(2)
            controller.refresh(auto=False)
        for refuse in (False,True):
            with self.subTest(refuse=refuse),tempfile.TemporaryDirectory() as directory:
                controller,backend,before,state,moves=self.swap_then_undo(directory,refuse=refuse,prepare=prepare,
                                                                         between=self.restyle if refuse else None)
                tiles=controller.resolved_rects('d1',0)
                controller._guard_slots()
                self.assertEqual(state()[0],before[0])
                self.assertEqual(backend.windows[1].rect,tiles[0])
                # Back where it was; into its tile when that is refused,
                # never left in the tile of the swap.
                self.assertEqual(backend.windows[2].rect,tiles[1] if refuse else before[1][2])
                self.assertEqual(controller._tile_rects[2][1],backend.windows[2].rect)

    def test_undo_places_a_minimized_window_that_refuses_its_saved_state(self):
        from dataclasses import replace
        def between(controller,backend):
            self.restyle(controller,backend)
            backend.windows[2]=replace(backend.windows[2],state='minimized')
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,before,state,moves=self.swap_then_undo(directory,refuse=True,between=between)
            self.assertEqual((state(),backend.windows[2].state),(before,'normal'))
            self.assertEqual(controller.status,'Arrangement restored.')

    def test_undo_places_nothing_while_tiling_is_off_or_paused(self):
        from dataclasses import replace
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,before,state,moves=self.swap_then_undo(directory)
            # The state from before tiling was turned on.
            done=len(backend.operations)
            controller.handle_action('undo')
            self.assertFalse(controller.running)
            self.assertEqual({h:backend.windows[h].rect for h in (1,2,3)},{h:record(h).rect for h in (1,2,3)})
            self.assertFalse([o for o in backend.operations[done:] if o[0]=='place'])
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,tile,grow=self.make(directory)
            controller.pause()
            controller.history.push(controller._snapshot())
            backend.windows[1]=replace(backend.windows[1],rect=Rect(300,300,500,400))
            backend.restore=lambda hwnd,snapshot: False
            done=len(backend.operations)
            controller.undo()
            self.assertTrue(controller.paused)
            self.assertFalse([o for o in backend.operations[done:] if o[0]=='place'])
            self.assertEqual(backend.windows[1].rect,Rect(300,300,500,400))
            self.assertEqual(controller.status,'Partially restored: some windows refused placement.')

    def test_redo_of_a_swap_places_the_windows_again(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,before,state,moves=self.swap_then_undo(directory,refuse=True,between=self.restyle)
            tiles=controller.resolved_rects('d1',0)
            backend.restore=lambda hwnd,snapshot: False
            controller.handle_action('redo')
            controller._guard_slots()
            self.assertEqual(state()[0],[2,1,3])
            self.assertEqual((backend.windows[2].rect,backend.windows[1].rect),(tiles[0],tiles[1]))

    def test_a_window_that_never_stays_in_its_tile_is_released(self):
        import time as clock
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,tile,grow=self.make(directory)
            now=clock.monotonic()
            controller._guard_fixed[1]=tuple(now-2.9+.3*i for i in range(9))
            grow();controller._guard_slots()
            self.assertIn(1,controller._guard_released)
            self.assertNotEqual(backend.windows[1].rect,tile)
            # Placed again by an arrangement: guarded again.
            controller._apply_profile(controller.profile('d1',0))
            self.assertNotIn(1,controller._guard_released)

    def test_a_gesture_without_an_end_does_not_disable_the_guard(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,tile,grow=self.make(directory)
            controller._enqueue_event({'type':'move_start','hwnd':999})
            grow();controller._guard_slots()
            self.assertEqual(backend.windows[1].rect,tile)

    def test_fullscreen_and_changing_displays_are_left_alone(self):
        from dataclasses import replace
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,tile,grow=self.make(directory)
            # A video going fullscreen in a tiled browser.
            backend.windows[1]=replace(backend.windows[1],rect=Rect(0,0,1920,1080))
            controller._guard_slots()
            self.assertEqual(backend.windows[1].rect,Rect(0,0,1920,1080))
            # Resolution changed, not rescanned yet: the tile may be stale.
            controller._guard_fixed.clear();grow()
            backend.displays=[Display('d1','D',Rect(0,0,2560,1440),primary=True)]
            controller._guard_slots()
            self.assertNotEqual(backend.windows[1].rect,tile)

    def test_a_window_moved_under_the_held_mouse_is_not_pulled_back(self):
        from dataclasses import replace
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,tile,grow=self.make(directory)
            # An application dragging its own window (no native move reported).
            backend.mouse_pressed=True
            dragged=Rect(tile.x+300,tile.y+40,tile.width,tile.height)
            backend.windows[1]=replace(backend.windows[1],rect=dragged)
            controller._guard_slots()
            self.assertEqual(backend.windows[1].rect,dragged)
            # Growing in place is clamped at once, even with the button held.
            controller._guard_fixed.clear();grow();controller._guard_slots()
            self.assertEqual(backend.windows[1].rect,tile)

    def test_an_app_growing_now_and_then_stays_guarded(self):
        import time as clock
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,tile,grow=self.make(directory)
            # Ten corrections spread over 9 s: clicks, not a stubborn app.
            now=clock.monotonic()
            controller._guard_fixed[1]=tuple(now-9+i for i in range(9))
            grow();controller._guard_slots()
            self.assertNotIn(1,controller._guard_released)
            self.assertEqual(backend.windows[1].rect,tile)

    def test_a_move_during_the_cooldown_is_checked_at_its_end(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend,tile,grow=self.make(directory)
            grow();controller._guard_slots(only=1)
            self.assertEqual(backend.windows[1].rect,tile)
            grow();controller._guard_slots(only=1)
            fixed=controller._guard_fixed[1][-1]
            self.assertAlmostEqual(controller._guard_recheck,fixed+.03,places=3)


class SettingsAndHistoryTests(unittest.TestCase):
    def setUp(self):
        self.temporary=tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)

    def make(self, windows, displays=1, apps=()):
        shown=[Display('d1','Primary',Rect(0,0,1920,1080),primary=True),
               Display('d2','Secondary',Rect(1920,0,1600,900))][:displays]
        backend=FakeBackend(shown,windows,apps)
        return Controller(backend,Repository(self.temporary.name)),backend

    def occupants(self, controller, display='d1', space=0):
        return [a.window_id if a else None for a in controller.profile(display,space).assignments]

    def test_closing_keeps_the_gap_when_close_gaps_is_off(self):
        """Close gaps when minimizing stays on: it must not fill the gap of a closed window."""
        controller,backend=self.make([record(i,f'app{i}') for i in range(1,5)])
        controller.update_settings(replace(controller.settings,compact_close=False))
        self.assertTrue(controller.settings.compact_minimize)
        controller.start()
        kept={h:backend.windows[h].rect for h in (2,3,4)}
        backend.remove_window(1);controller.refresh()
        self.assertEqual(self.occupants(controller),[None,2,3,4])
        self.assertEqual({h:backend.windows[h].rect for h in (2,3,4)},kept)
        # A new window takes the gap.
        backend.add_window('new',hwnd=9);controller.refresh()
        self.assertEqual(self.occupants(controller),[9,2,3,4])
        # Minimizing still closes its own gap.
        backend.windows[2]=replace(backend.windows[2],state='minimized');controller.refresh()
        self.assertEqual(self.occupants(controller),[9,3,4])

    def test_closing_fills_the_gap_when_close_gaps_is_on(self):
        controller,backend=self.make([record(i,f'app{i}') for i in range(1,5)])
        controller.start()
        backend.remove_window(1);controller.refresh()
        self.assertEqual(self.occupants(controller),[2,3,4])

    def archive(self, templates=(), profiles=(), raw=None):
        path=Path(self.temporary.name)/'archive.json'
        path.write_text(json.dumps({'format':'smartgrid-layouts','version':1,
            'templates':raw if raw is not None else [asdict(t) for t in templates],'profiles':[asdict(p) for p in profiles]}))
        return path

    def test_export_holds_only_the_named_layouts(self):
        controller,backend=self.make([record(1)])
        backup=Path(self.temporary.name)/'backup.json'
        with self.assertRaises(ValueError):
            controller.export_archive(backup)
        self.assertFalse(backup.exists())
        controller.save_profile_template('Work',SpaceProfile('d1',0,'2x2',assignments=[Assignment('app',1)]))
        controller.profile('d1',0).assignments=[Assignment('app',1)]
        controller.repository.variants={'x':{'display_id':'d1','space':0}}
        controller.export_archive(backup)
        data=json.loads(backup.read_text())
        self.assertEqual(set(data),{'format','version','templates'})
        self.assertEqual([t['name'] for t in data['templates']],['Work'])
        self.assertIsNone(data['templates'][0]['assignments'][0]['window_id'])

    def test_import_replaces_the_layouts_with_the_same_ids_and_order(self):
        controller,backend=self.make([record(1)])
        controller.templates=[LayoutTemplate('a','A','2x2'),LayoutTemplate('b','B','3x2'),LayoutTemplate('c','C','2x2')]
        controller.profile('d1',0).assignments=[Assignment('app')]
        profiles=deepcopy(controller.profiles)
        controller.delete_template('c')
        incoming=[LayoutTemplate('z','Z','custom',[Tile('one',0,0,1,1)]),LayoutTemplate('a','A renamed','2x2'),LayoutTemplate('b','B','3x2')]
        preview=controller.preview_import(self.archive(incoming,[SpaceProfile('d9',4,'2x2')]))
        self.assertEqual((preview['deleted'],preview['changed'],preview['identical']),([],['A'],False))
        controller.apply_import(preview)
        self.assertEqual([(t.id,t.name) for t in controller.templates],[('z','Z'),('a','A renamed'),('b','B')])
        self.assertEqual(controller.profiles,profiles)
        # The layout deleted before the import does not come back.
        controller.undo_delete_template()
        self.assertEqual(len(controller.templates),3)
        self.assertEqual([t.id for t in Repository(self.temporary.name).load_layouts()[0]],['z','a','b'])
        again=controller.preview_import(self.archive(incoming[1:]))
        self.assertEqual((again['deleted'],again['changed'],again['identical']),(['Z'],[],False))
        same=Path(self.temporary.name)/'same.json'
        controller.export_archive(same)
        self.assertTrue(controller.preview_import(same)['identical'])

    def test_import_of_an_old_archive_ignores_its_profiles(self):
        controller,backend=self.make([record(1)])
        path=Path(self.temporary.name)/'old.json'
        path.write_text(json.dumps({'format':'smartgrid-layouts','version':1,
            'templates':[asdict(LayoutTemplate('one','One','2x2'))],
            'profiles':[{'bad':True}],'variants':'broken'}))
        profiles=deepcopy(controller.profiles)
        controller.import_archive(path)
        self.assertEqual([t.name for t in controller.templates],['One'])
        self.assertEqual(controller.profiles,profiles)

    def test_refused_imports_change_nothing(self):
        controller,backend=self.make([record(1)])
        controller.templates=[LayoutTemplate('a','A')]
        before=deepcopy(controller.templates)
        cases={'empty':[],'duplicate':[asdict(LayoutTemplate('x','Same')),asdict(LayoutTemplate('y','same'))],
               'invalid':[{'id':'bad','name':'Bad','preset':'custom','tiles':[]}],'nameless':[asdict(LayoutTemplate('n',''))]}
        for case,raw in cases.items():
            with self.subTest(case=case):
                with self.assertRaises(ValueError) as error:
                    controller.import_archive(self.archive(raw=raw))
                self.assertTrue(str(error.exception).startswith('Import failed, nothing was changed.'))
                self.assertEqual(controller.templates,before)
        # Two layouts sharing an id in the file are both kept.
        controller.import_archive(self.archive([LayoutTemplate('x','One'),LayoutTemplate('x','Two')]))
        self.assertEqual(len({t.id for t in controller.templates}),2)

    def test_import_is_abandoned_when_the_layouts_changed_meanwhile(self):
        controller,backend=self.make([record(1)])
        controller.templates=[LayoutTemplate('a','A')]
        preview=controller.preview_import(self.archive([LayoutTemplate('b','B')]))
        controller.delete_template('a')
        with self.assertRaises(ValueError) as error:
            controller.apply_import(preview)
        self.assertIn('nothing was changed',str(error.exception))
        self.assertEqual(controller.templates,[])

    def test_undo_history_survives_an_import(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        backend.windows[2]=replace(backend.windows[2],rect=Rect(5,5,300,300))
        controller.arrange('d1')
        controller.import_archive(self.archive([LayoutTemplate('one','One','2x2')]))
        self.assertTrue(controller.history.can_undo)

    def test_a_space_with_more_windows_than_tiles_is_saved_as_the_grid_shown(self):
        for preset,tiles,size in [('2x2',[],4),('custom',[Tile('one',0,0,.5,1),Tile('two',.5,0,.5,1)],2)]:
            with self.subTest(preset=preset):
                controller,backend=self.make([record(i,f'app{i}') for i in range(1,7)])
                controller.profiles[('d1',0)]=SpaceProfile('d1',0,preset=preset,tiles=tiles)
                controller.start()
                self.assertEqual(len(controller.profile('d1',0).assignments),6)
                template=controller.save_template(f'Saved {preset}','d1',0)
                self.assertEqual([a.app_id for a in template.assignments],[f'app{i}' for i in range(1,7)])
                self.assertEqual((template.preset,template.tiles),('3x2',[]))
                reloaded=Repository(self.temporary.name)
                self.assertIn(template.id,[t.id for t in reloaded.load_layouts()[0]]);self.assertFalse(reloaded.errors)

    def test_arranging_again_without_a_change_keeps_redo(self):
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        backend.windows[2]=replace(backend.windows[2],rect=Rect(5,5,300,300))
        controller.arrange('d1')
        placed=backend.windows[2].rect
        controller.undo()
        self.assertEqual(backend.windows[2].rect,Rect(5,5,300,300))
        self.assertTrue(controller.history.can_redo)
        undo=controller.history.undo_count
        # Nothing to arrange on the other display: Redo is still there.
        controller.redo();controller.undo()
        backend.windows[2]=replace(backend.windows[2],rect=placed)
        controller.arrange('d1')
        self.assertEqual(controller.history.undo_count,undo)
        self.assertTrue(controller.history.can_redo)
        # An arrangement that moves a window is undone as before.
        backend.windows[2]=replace(backend.windows[2],rect=Rect(9,9,300,300))
        controller.arrange('d1')
        self.assertEqual(controller.history.undo_count,undo+1)
        self.assertFalse(controller.history.can_redo)
        controller.undo()
        self.assertEqual(backend.windows[2].rect,Rect(9,9,300,300))
        # Resetting resized proportions is a change too.
        controller.redo()
        controller.profile('d1',0).resize_tiles=[Tile('a',0,0,.7,1),Tile('b',.7,0,.3,1)]
        undo=controller.history.undo_count
        controller.arrange('d1')
        self.assertEqual(controller.history.undo_count,undo+1)

    def test_a_window_floating_by_its_app_rule_is_not_toggled(self):
        controller,backend=self.make([record(1,'tool'),record(2)])
        controller.update_settings(replace(controller.settings,excluded_apps=['tool']))
        controller.start()
        original=backend.windows[1].rect
        controller.undo();controller.redo();controller.undo()
        self.assertTrue(controller.always_floating(controller._window(1)))
        self.assertFalse(controller.always_floating(controller._window(2)))
        counts=(controller.history.undo_count,controller.history.redo_count)
        backend.foreground_hwnd=1
        for _ in range(2):
            controller.handle_action('float')
            self.assertEqual(backend.windows[1].rect,original)
            self.assertNotIn(1,controller._floating)
            self.assertEqual((controller.history.undo_count,controller.history.redo_count),counts)
        # Another window still floats and tiles.
        controller.redo()
        controller.toggle_float(2);self.assertIn(2,controller._floating)
        self.assertFalse(controller.always_floating(controller._window(2)))
        controller.toggle_float(2);self.assertNotIn(2,controller._floating)

    def test_swap_mode_ends_when_another_window_takes_the_keyboard(self):
        controller,backend=self.make([record(1),record(2),record(3)])
        controller.start()
        backend.foreground_hwnd=1;controller.begin_swap()
        controller.swap_direction('right')
        swapped=self.occupants(controller)
        self.assertNotEqual(swapped,[1,2,3])
        # Its own window keeps swap mode, whatever the event says.
        controller._handle_event({'type':'foreground','hwnd':3})
        self.assertIsNotNone(controller._swap_snapshot)
        # The taskbar or a SmartGrid window too.
        backend.is_shell_surface=lambda hwnd:hwnd==77
        backend.foreground_hwnd=77;controller._handle_event({'type':'foreground','hwnd':77})
        self.assertIsNotNone(controller._swap_snapshot)
        undo=controller.history.undo_count
        backend.foreground_hwnd=3;controller._handle_event({'type':'foreground','hwnd':3})
        self.assertIsNone(controller._swap_snapshot)
        # The swaps made are kept, and undone in one step.
        self.assertEqual(self.occupants(controller),swapped)
        self.assertEqual(controller.history.undo_count,undo+1)
        controller.swap_direction('left')
        self.assertEqual(self.occupants(controller),swapped)

    def test_space_shortcuts_stay_on_the_display_just_emptied(self):
        controller,backend=self.make([record(1),record(3),record(2,display='d2')],displays=2)
        controller.start()
        backend.foreground_hwnd=2
        controller.handle_action('space2')
        self.assertEqual(controller.active_spaces,{'d1':0,'d2':1})
        self.assertEqual(backend.windows[2].state,'minimized')
        # Windows gives the keyboard to a window of the other display.
        backend.foreground_hwnd=1;controller._handle_event({'type':'foreground','hwnd':1})
        self.assertEqual(controller.current_display_id(),'d2')
        controller.handle_action('space1')
        self.assertEqual(controller.active_spaces,{'d1':0,'d2':0})
        self.assertEqual(backend.windows[2].state,'normal')
        # With no window in front either.
        backend.foreground_hwnd=2;controller.handle_action('space3')
        backend.foreground_hwnd=0;controller._handle_event({'type':'foreground','hwnd':0})
        controller.handle_action('space1')
        self.assertEqual(controller.active_spaces,{'d1':0,'d2':0})
        # Once the user focuses another window, its display is the target.
        backend.foreground_hwnd=2;controller.handle_action('space2')
        backend.foreground_hwnd=1;controller._handle_event({'type':'foreground','hwnd':1})
        backend.foreground_hwnd=3;controller._handle_event({'type':'foreground','hwnd':3})
        self.assertEqual(controller.current_display_id(),'d1')
        controller.handle_action('space3')
        self.assertEqual(controller.active_spaces,{'d1':2,'d2':1})
        # A switch asked for another display (tray menu) keeps the keyboard's.
        backend.foreground_hwnd=0
        controller.switch_space('d2',0);controller.switch_space('d2',1)
        self.assertEqual(controller.current_display_id(),'d1')

    def test_an_app_that_cannot_open_is_said_reserved_only_when_pinned(self):
        for pins,expected in [((False,False),'Could not open: ghost, other.'),
                              ((True,True),'Could not open: ghost, other. Their tiles remain reserved.'),
                              ((True,False),'Could not open: ghost, other. Tiles remain reserved for: ghost.')]:
            with self.subTest(pins=pins):
                controller,backend=self.make([record(1,'app')])
                controller.refresh();controller.refresh_apps()
                controller.templates=[LayoutTemplate('t','T','auto',assignments=[
                    Assignment('app'),Assignment('ghost',None,pins[0]),Assignment('other',None,pins[1])])]
                result=controller.restore_template('t','d1',0)
                self.assertEqual(result.unavailable,['ghost','other'])
                self.assertEqual(controller.last_error,expected)
                # As said: only the pinned tiles are still there afterwards.
                backend.add_window('late');controller.refresh()
                kept=[a.app_id for a in controller.profile('d1',0).assignments if a and not a.window_id]
                self.assertEqual(kept,[app for app,pinned in zip(('ghost','other'),pins) if pinned])

    def test_shortcuts_are_suspended_while_one_is_recorded(self):
        class Hotkeys:
            def __init__(self): self.calls=[]
            def register(self, mapping): self.calls.append(('register',dict(mapping)));return {}
            def unregister(self): self.calls.append(('unregister',))
            def stop(self): pass
        controller,backend=self.make([record(1),record(2)])
        controller.start()
        hotkeys=controller._hotkeys=Hotkeys()
        controller.suspend_hotkeys(True)
        self.assertEqual(hotkeys.calls,[('unregister',)])
        # A setting saved meanwhile does not bring them back.
        controller.update_settings(replace(controller.settings,gap=20))
        self.assertEqual(hotkeys.calls,[('unregister',)])
        controller.suspend_hotkeys(False)
        self.assertEqual(hotkeys.calls[-1][0],'register')
        self.assertEqual(hotkeys.calls[-1][1]['float'],'Ctrl+Alt+F')
        # Swap mode ends first: its keys would stay taken.
        backend.foreground_hwnd=1;controller.begin_swap()
        controller.suspend_hotkeys(True)
        self.assertIsNone(controller._swap_snapshot)
        self.assertEqual(hotkeys.calls[-1],('unregister',))


class ScreenWakeTests(unittest.TestCase):
    """A display turned off and on goes through transient modes and work areas."""
    TEAMS='aumid:msteams_8wekyb3d8bbwe!MSTeams'

    def make(self, directory):
        display=Display('d1','D',Rect(0,0,2560,1400),primary=True)
        backend=FakeBackend([display],[record(1,self.TEAMS),record(2,'app'),record(3,'other')],[ApplicationRef(self.TEAMS,'Microsoft Teams')])
        backend.auto_launch=False
        controller=Controller(backend,Repository(directory))
        controller.profiles[('d1',0)]=SpaceProfile('d1',0,assignments=[Assignment(self.TEAMS,1,True),Assignment('app',2),Assignment('other',3)])
        controller.start()
        return backend,controller

    def test_a_tiled_teams_window_shrunk_small_is_not_taken_for_a_notification(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory)
            backend.windows[1]=replace(backend.windows[1],rect=Rect(0,0,366,268));controller.refresh()
            self.assertFalse(controller.always_floating(controller._window(1)))
            self.assertEqual(controller.profile('d1',0).assignments[0].window_id,1)
            self.assertEqual(controller.reserved_slots(),[])
            # A Teams toast never tiled is still left alone.
            backend.windows[4]=replace(record(4,self.TEAMS),rect=Rect(2100,1000,366,268));controller.refresh()
            self.assertTrue(controller.always_floating(controller._window(4)))

    def test_a_teams_window_out_of_its_tile_shrunk_small_is_a_notification_again(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory)
            controller.profile('d1',0).assignments[0]=Assignment(self.TEAMS,None,True)
            backend.windows[1]=replace(backend.windows[1],rect=Rect(0,0,366,268));controller.refresh()
            self.assertTrue(controller.always_floating(controller._window(1)))

    def test_a_teams_window_standing_in_a_small_tile_without_its_link_is_no_notification(self):
        for forget_tiles in (False,True):
            with self.subTest(forget_tiles=forget_tiles),tempfile.TemporaryDirectory() as directory:
                display=Display('d1','D',Rect(0,0,2560,1400),primary=True)
                apps=[self.TEAMS]+[f'app{i}' for i in range(2,22)]
                backend=FakeBackend([display],[record(i+1,app) for i,app in enumerate(apps)],[ApplicationRef(self.TEAMS,'Microsoft Teams')])
                backend.auto_launch=False
                controller=Controller(backend,Repository(directory))
                controller.profiles[('d1',0)]=SpaceProfile('d1',0,assignments=[Assignment(app,i+1,i==0) for i,app in enumerate(apps)])
                controller.start()
                tile=backend.windows[1].rect
                self.assertTrue(tile.width<520 and tile.height<300,tile)
                # The link is lost; the window has not moved.
                controller.profile('d1',0).assignments[0]=Assignment(self.TEAMS,None,True)
                if forget_tiles: controller._tile_rects.clear()
                self.assertFalse(controller.always_floating(controller._window(1)))
                self.assertTrue(controller._has_open_window(self.TEAMS))
                controller.arrange('d1')
                self.assertEqual(controller.profile('d1',0).assignments[0].window_id,1)
                self.assertEqual(backend.windows[1].rect,tile)
                # A toast elsewhere on the screen is still left alone.
                backend.windows[30]=replace(record(30,self.TEAMS),rect=Rect(2100,1050,366,268));controller.refresh()
                self.assertTrue(controller.always_floating(controller._window(30)))

    def test_a_tiled_teams_window_shrunk_small_stays_in_the_grid_with_tiling_off(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory)
            controller.stop()
            backend.windows[1]=replace(backend.windows[1],rect=Rect(0,0,366,268));controller.refresh()
            self.assertFalse(controller.always_floating(controller._window(1)))
            controller.start()
            self.assertEqual(controller.profile('d1',0).assignments[0].window_id,1)
            self.assertIn(1,controller._tile_rects)

    def test_a_held_arrangement_survives_a_rescan_without_arrangement(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory)
            backend.displays=[Display('d1','D',Rect(0,0,2560,1300),primary=True)];controller.refresh()
            controller._screens_changed-=DISPLAY_SETTLE
            controller.refresh(auto=False)
            self.assertTrue(controller._reflow_due)
            controller.refresh()
            self.assertFalse(controller._reflow_due)
            self.assertTrue(all(backend.windows[h].rect.height<=1300 for h in (1,2,3)))

    def test_windows_are_arranged_once_the_display_has_settled(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory)
            tiled={h:backend.windows[h].rect for h in (1,2,3)}
            # Waking up: a transient small mode, then the real one again.
            backend.displays=[Display('d1','D',Rect(0,0,800,560),primary=True)];controller.refresh()
            self.assertEqual({h:backend.windows[h].rect for h in (1,2,3)},tiled)
            self.assertTrue(controller._reflow_due)
            backend.displays=[Display('d1','D',Rect(0,0,2560,1300),primary=True)];controller.refresh()
            self.assertEqual({h:backend.windows[h].rect for h in (1,2,3)},tiled)
            controller._screens_changed-=DISPLAY_SETTLE
            controller.refresh()
            self.assertFalse(controller._reflow_due)
            rects=controller.resolved_rects('d1',0)
            self.assertTrue(all(backend.windows[h].rect.height<=1300 for h in (1,2,3)))
            self.assertEqual(len(rects),3)
            self.assertEqual(controller.reserved_slots(),[])

    def test_a_virtual_desktop_switch_is_not_held(self):
        with tempfile.TemporaryDirectory() as directory:
            backend,controller=self.make(directory)
            backend.displays=[Display('d1@desktop:second','D',Rect(0,0,2560,1400),primary=True)];controller.refresh()
            self.assertFalse(controller._reflow_due)

class SurfaceRealignTests(unittest.TestCase):
    def make(self, directory):
        display=Display('d1','D',Rect(0,0,1920,1080),primary=True)
        backend=FakeBackend([display],[record(1),record(2),record(3)],[])
        controller=Controller(backend,Repository(directory));controller.start()
        backend.realigned.clear();controller._last_realign=0.0
        return controller,backend

    def test_the_beat_realigns_the_surfaces_of_tiled_windows_only(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller._tile_rects.pop(3)
            controller._realign_surfaces()
            self.assertEqual(sorted(backend.realigned),[1,2])
            # At most every 0.2 s.
            controller._realign_surfaces()
            self.assertEqual(len(backend.realigned),2)
            controller._last_realign=0.0;controller._realign_surfaces()
            self.assertEqual(len(backend.realigned),4)

    def test_nothing_is_realigned_when_tiling_is_stopped(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller.stop();backend.realigned.clear();controller._last_realign=0.0
            controller._realign_surfaces()
            self.assertEqual(backend.realigned,[])
            # Even with tiles left behind.
            controller._tile_rects[1]=('d1',Rect(0,0,10,10))
            controller._realign_surfaces()
            self.assertEqual(backend.realigned,[])

    def test_a_failing_or_missing_backend_method_does_not_stop_the_beat(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            seen=[]
            def failing(hwnd):
                seen.append(hwnd)
                raise OSError('gone')
            backend.realign_surfaces=failing
            with self.assertLogs('smartgrid.core.controller',level='ERROR'):
                controller._realign_surfaces()
            self.assertEqual(sorted(seen),[1,2,3])
            controller.backend=type('Bare',(),{})();controller._last_realign=0.0
            controller._realign_surfaces()

    def test_the_event_loop_runs_it_outside_the_slot_guard(self):
        with tempfile.TemporaryDirectory() as directory:
            controller,backend=self.make(directory)
            controller.settings.force_resize=False
            calls=[]
            def once():
                calls.append(1);controller._stop_event.set()
            controller._realign_surfaces=once
            controller._event_loop()
            self.assertEqual(calls,[1])
