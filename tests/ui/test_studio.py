"""Offscreen Qt regressions. These verify widgets, not the Windows compositor."""
import os
os.environ['QT_QPA_PLATFORM']='offscreen'
import tempfile
import time
import unittest
from pathlib import Path
from unittest import mock
from PySide6.QtWidgets import QApplication, QFileDialog, QMessageBox
from smartgrid.__main__ import demo_backend
from smartgrid.core.controller import Controller
from smartgrid.core.models import Assignment, LayoutTemplate, SpaceProfile
from smartgrid.core.geometry import valid_tiles
from smartgrid.storage.repository import Repository
from smartgrid.ui.bridge import bridge_for
from smartgrid.ui.studio import Studio
from smartgrid.ui.preferences import Preferences
from smartgrid.ui.quick_switcher import QuickSwitcher
from smartgrid.ui.theme import apply_theme


class UITests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app=QApplication.instance() or QApplication([])

    def setUp(self):
        self.temp=tempfile.TemporaryDirectory()
        self.controller=Controller(demo_backend(),Repository(self.temp.name))
        self.controller.refresh_apps()
        apply_theme(self.controller.settings)
        self.widgets=[]

    def tearDown(self):
        bridge_for(self.controller).shutdown()
        for widget in self.widgets:
            widget.hide()
            widget.deleteLater()
        self.app.processEvents()
        self.controller.quit()
        self.temp.cleanup()

    def test_guide_updates_are_coalesced_until_drawn(self):
        bridge=bridge_for(self.controller)
        drawn=[]
        bridge.guides.connect(lambda:drawn.append(1))
        for _ in range(20):
            self.controller._notify_guides()
        self.app.processEvents()
        self.assertEqual(len(drawn),1)
        bridge.guides_queued=False
        self.controller._notify_guides()
        self.app.processEvents()
        self.assertEqual(len(drawn),2)

    def settle(self):
        deadline=time.monotonic()+5
        while bridge_for(self.controller).pending and time.monotonic()<deadline:
            self.app.processEvents()
            time.sleep(.01)
        self.app.processEvents()
        self.assertEqual(bridge_for(self.controller).pending,0)

    def test_import_asks_only_when_layouts_would_be_lost(self):
        prefs=Preferences(self.controller);self.widgets.append(prefs)
        backup=str(Path(self.temp.name)/'backup.json')
        self.controller.templates=[LayoutTemplate('a','A','2x2')]
        self.controller.export_archive(backup)
        self.controller.templates=[LayoutTemplate('a','A','3x2'),LayoutTemplate('b','B')]
        asked=[]
        def answer(text):
            def run(box):
                asked.append(box.text())
                next(b for b in box.buttons() if b.text()==text).click()
            return run
        with mock.patch.object(QFileDialog,'getOpenFileName',return_value=(backup,'')):
            with mock.patch.object(QMessageBox,'exec',answer('Cancel')):
                prefs.import_archive();self.settle()
            self.assertEqual([t.name for t in self.controller.templates],['A','B'])
            self.assertIn('Deleted: B',asked[0]);self.assertIn('Changed: A',asked[0])
            with mock.patch.object(QMessageBox,'exec',answer('Replace')):
                prefs.import_archive();self.settle()
            self.assertEqual([(t.name,t.preset) for t in self.controller.templates],[('A','2x2')])
            with mock.patch.object(QMessageBox,'information') as information:
                prefs.import_archive();self.settle()
            self.assertIn('Nothing to import',information.call_args[0][2])
            # Nothing lost: no question.
            self.controller.templates=[]
            with mock.patch.object(QMessageBox,'exec',side_effect=AssertionError):
                prefs.import_archive();self.settle()
            self.assertEqual([t.name for t in self.controller.templates],['A'])
        self.assertEqual(len(asked),2)

    def test_preferences_apply_immediately_reset_and_flush_on_escape(self):
        prefs=Preferences(self.controller);self.widgets.append(prefs)
        prefs.controls['gap'].setValue(24)
        deadline=time.monotonic()+2
        while time.monotonic()<deadline and self.controller.settings.gap!=24:
            self.app.processEvents();time.sleep(.01)
        self.settle();self.assertEqual(self.controller.settings.gap,24)
        prefs.resets['gap'].click();prefs.reject();self.settle()
        self.assertEqual(self.controller.settings.gap,12)
        self.assertEqual(prefs.tabs.tabText(1),'Applications')

    def test_saved_preview_requires_edit_and_save_is_inline(self):
        profile=self.controller.draft('demo-primary',0).profile
        self.controller.save_profile_template('Work',profile)
        studio=Studio(self.controller);self.widgets.append(studio);studio.show();self.settle()
        studio.mode_combo.setCurrentIndex(studio.mode_combo.findData('edit'))
        self.assertFalse(studio.canvas.isEnabled())
        studio.edit_button.click();self.assertTrue(studio.canvas.isEnabled())
        studio.save_template();self.assertTrue(studio.name_row.isVisible())
        self.assertFalse(studio.replace_row.isVisible())
        studio.hide();studio.close()

    def test_saved_list_selection_and_inline_space_sharing(self):
        self.controller.start()
        first=self.controller.save_profile_template('First',self.controller.profile('demo-primary',0))
        second=self.controller.save_profile_template('Second',self.controller.profile('demo-primary',0))
        studio=Studio(self.controller);self.widgets.append(studio);studio.show();self.settle()
        studio.mode_combo.setCurrentIndex(studio.mode_combo.findData('edit'))
        for row in range(studio.saved_list.count()):
            if studio.saved_list.item(row).data(256)==second.id: studio.saved_list.setCurrentRow(row);break
        self.assertEqual(studio.template_id,second.id);self.assertFalse(studio.canvas.isEnabled())
        # A window is shared by assigning it in another space of the same display.
        studio.mode_combo.setCurrentIndex(0);self.settle()
        window_id=self.controller.draft('demo-primary',0).profile.assignments[0].window_id
        studio._space_changed(1);studio.select_tile(0)
        self.assertIs(studio.stack.currentWidget(),studio.library)
        studio.drop_assignment(0,{'app_id':'browser','window_id':window_id});self.settle()
        self.assertIs(studio.stack.currentWidget(),studio.canvas)
        self.assertTrue(any(a and a.window_id==window_id for a in self.controller.draft('demo-primary',0).profile.assignments))
        self.assertTrue(any(a and a.window_id==window_id for a in self.controller.draft('demo-primary',1).profile.assignments))
        self.assertEqual(studio._window_location(self.controller._window(window_id)),'Space 1, Space 2')

    def test_picker_row_click_restores_and_has_no_preview_panel(self):
        self.controller.save_profile_template('Work',self.controller.profile('demo-primary',0))
        picker=QuickSwitcher(self.controller);self.widgets.append(picker);picker.show();self.settle()
        self.assertFalse(picker.preview.parentWidget().isVisible())
        self.assertFalse(picker.restore.isVisible())
        picker.list.itemClicked.emit(picker.list.currentItem());self.settle()
        self.assertFalse(picker.isVisible());self.assertTrue(self.controller.running)

    def test_studio_and_preferences_construct_at_small_and_dense_sizes(self):
        studio=Studio(self.controller); self.widgets.append(studio)
        studio.show(); self.settle()
        for preset in ['2x2','5x5']:
            self.controller.set_preset('demo-primary',0,preset)
            studio.refresh_from_controller()
            studio.resize(650,500); self.app.processEvents()
            self.assertGreater(studio.canvas.width(),100)
        prefs=Preferences(self.controller); self.widgets.append(prefs)
        prefs.show(); self.settle()
        settings=prefs.collect_settings()
        self.assertEqual(settings.gap,self.controller.settings.gap)

    def test_former_identity_of_an_application_is_no_second_rule_row(self):
        from smartgrid.core.models import ApplicationRef
        from PySide6.QtCore import Qt
        alias,explorer='aumid:microsoft.windows.explorer',r'exe:c:\windows\explorer.exe'
        # The former identity is in the list while an arrangement still holds it.
        self.controller.apps=[ApplicationRef(explorer,'File Explorer',r'C:\Windows\explorer.exe','','',True),
                              ApplicationRef(alias,'File Explorer',r'C:\Windows\explorer.exe')]
        self.controller.app_aliases={alias:explorer}
        prefs=Preferences(self.controller); self.widgets.append(prefs)
        prefs._apps_loaded=True;prefs.refresh_rules()
        def rows():
            return [prefs.rules.topLevelItem(i).child(j).data(0,Qt.ItemDataRole.UserRole)
                    for i in range(prefs.rules.topLevelItemCount()) for j in range(prefs.rules.topLevelItem(i).childCount())]
        self.assertEqual([r for r in rows() if r in (alias,explorer)],[explorer])
        self.assertEqual(prefs.app_input.findData(alias),-1)
        # A rule saved under it stays listed, so that it can be removed.
        prefs.excluded.setPlainText(alias);prefs.refresh_rules()
        self.assertEqual(sorted(r for r in rows() if r in (alias,explorer)),sorted([alias,explorer]))

        from smartgrid.core.models import ApplicationRef
        from PySide6.QtCore import Qt
        self.controller.apps=[ApplicationRef('exe:spotify.exe','Spotify'),ApplicationRef('exe:code.exe','Code')]
        prefs=Preferences(self.controller); self.widgets.append(prefs)
        prefs._apps_loaded=True;prefs.refresh_rules()
        def tree(app_id):
            for i in range(prefs.rules.topLevelItemCount()):
                group=prefs.rules.topLevelItem(i)
                for j in range(group.childCount()):
                    if group.child(j).data(0,Qt.ItemDataRole.UserRole)==app_id: return group.child(j).child(0)
        overlay=lambda:prefs.overlay_apps.item(0)
        self.assertIsNone(tree('exe:spotify.exe'))
        self.assertEqual((overlay().text(),overlay().checkState()),('Spotify',Qt.CheckState.Checked))
        self.assertFalse(prefs.apps_reset.isEnabled())
        overlay().setCheckState(Qt.CheckState.Unchecked)
        self.assertEqual(prefs.collect_settings().included_apps,['exe:spotify.exe'])
        prefs.refresh_rules();self.assertTrue(prefs.apps_reset.isEnabled())
        prefs._reset_overlay_apps();prefs.refresh_rules()
        self.assertEqual(prefs.collect_settings().included_apps,[])
        self.assertEqual(overlay().checkState(),Qt.CheckState.Checked)
        tree('exe:code.exe').setCheckState(0,Qt.CheckState.Checked)
        self.assertEqual(prefs.collect_settings().excluded_apps,['exe:code.exe'])

    def test_handle_rules_can_be_set_removed_and_restored(self):
        from smartgrid.core.models import ApplicationRef
        from PySide6.QtCore import Qt
        mstsc=r'exe:C:\Windows\System32\mstsc.exe'
        self.controller.apps=[ApplicationRef(mstsc,'Remote Desktop Connection'),ApplicationRef('exe:code.exe','Code')]
        prefs=Preferences(self.controller); self.widgets.append(prefs)
        prefs._apps_loaded=True;prefs.refresh_rules()
        def row(app_id):
            for i in range(prefs.rules.topLevelItemCount()):
                group=prefs.rules.topLevelItem(i)
                for j in range(group.childCount()):
                    if group.child(j).data(0,Qt.ItemDataRole.UserRole)==app_id: return group,group.child(j)
        group,item=row(mstsc)
        self.assertTrue(group.text(0).startswith('Configured'))
        self.assertEqual(prefs.rules.itemWidget(item.child(1),1).currentData(),'right')
        self.assertEqual(item.child(2).checkState(0),Qt.CheckState.Checked)
        prefs.remove_rules(mstsc,'Remote Desktop Connection');prefs.refresh_rules()
        settings=prefs.collect_settings()
        self.assertNotIn('mstsc.exe',settings.action_positions);self.assertNotIn('mstsc.exe',settings.action_colors)
        self.assertTrue(row(mstsc)[0].text(0).startswith('Other'))
        self.assertFalse(prefs.removed_bar.isHidden())
        prefs._undo_remove_rules();prefs.refresh_rules()
        self.assertEqual(prefs.collect_settings().action_positions['mstsc.exe'],'right')
        self.assertTrue(prefs.removed_bar.isHidden())
        _,code=row('exe:code.exe')
        prefs.rules.itemWidget(code.child(1),1).setCurrentIndex(2)
        code.child(2).setCheckState(0,Qt.CheckState.Checked)
        settings=prefs.collect_settings()
        self.assertEqual((settings.action_positions['exe:code.exe'],settings.action_colors['exe:code.exe']),('top','#ed5b00'))
        prefs.refresh_rules();self.assertTrue(row('exe:code.exe')[0].text(0).startswith('Configured'))

    def test_window_actions_follow_the_handle_position(self):
        from smartgrid.ui.window_actions import WindowActions
        actions=WindowActions(); self.widgets.append(actions)
        actions.set_style('top','#ed5b00')
        self.assertEqual((actions.width(),actions.height(),actions.handle.width(),actions.handle.height()),(176,44,40,28))
        self.assertEqual((actions.handle.chevron,actions.handle.color),('down','#ed5b00'))
        actions.set_style('left',None)
        self.assertEqual((actions.width(),actions.handle.width(),actions.handle.chevron),(44,28,'next'))

    def test_applications_can_be_added_to_the_overlay_list(self):
        from smartgrid.core.models import ApplicationRef
        from PySide6.QtCore import Qt
        self.controller.apps=[ApplicationRef('exe:spotify.exe','Spotify'),ApplicationRef('exe:code.exe','Code')]
        prefs=Preferences(self.controller); self.widgets.append(prefs)
        prefs._apps_loaded=True;prefs.refresh_rules()
        names=lambda:[prefs.overlay_apps.item(i).text() for i in range(prefs.overlay_apps.count())]
        prefs.app_input.setEditText('code');prefs._add_overlay_app()
        self.assertEqual(names(),['Code (added)','Spotify'])
        self.assertEqual(prefs.collect_settings().overlay_apps_added,['exe:code.exe'])
        self.assertEqual(prefs.app_input.findText('Code'),-1)
        prefs.overlay_apps.item(0).setCheckState(Qt.CheckState.Unchecked);prefs.refresh_rules()
        self.assertEqual((names(),prefs.collect_settings().overlay_apps_added),(['Spotify'],[]))
        prefs.app_input.setEditText('Code');prefs._add_overlay_app()
        prefs._reset_overlay_apps();prefs.refresh_rules()
        self.assertEqual((names(),prefs.collect_settings().overlay_apps_added),(['Spotify'],[]))

    def test_overlay_keywords_save_only_changes_and_reset(self):
        from smartgrid.core.models import ApplicationRef
        from PySide6.QtCore import Qt
        self.controller.apps=[ApplicationRef('exe:spotify.exe','Spotify'),ApplicationRef('exe:acme.exe','Acme Monitor')]
        prefs=Preferences(self.controller); self.widgets.append(prefs)
        prefs._apps_loaded=True
        word=lambda w:next(prefs.words.item(i) for i in range(prefs.words.count()) if prefs.words.item(i).data(Qt.ItemDataRole.UserRole)==w)
        word('spotify').setCheckState(Qt.CheckState.Unchecked)
        prefs.word_input.setText('  Acme  ');prefs._add_word()
        settings=prefs.collect_settings()
        self.assertEqual((settings.overlay_words_added,settings.overlay_words_removed),(['acme'],['spotify']))
        prefs.refresh_rules()
        self.assertEqual([prefs.overlay_apps.item(i).text() for i in range(prefs.overlay_apps.count())],['Acme Monitor'])
        prefs._reset_words()
        settings=prefs.collect_settings()
        self.assertEqual((settings.overlay_words_added,settings.overlay_words_removed),([],[]))
        self.assertFalse(prefs.words_reset.isEnabled())

    def test_several_tiles_of_one_application_can_be_pinned(self):
        studio=Studio(self.controller); self.widgets.append(studio)
        for index in (0,1): self.controller.set_assignment('demo-primary',0,index,Assignment('editor'))
        studio.refresh_from_controller();self.settle()
        for index in (0,1):
            studio.selected_index=index;studio._pin_changed(True);self.settle()
        profile=self.controller.draft('demo-primary',0).profile
        self.assertEqual([a.pinned for a in profile.assignments[:2]],[True,True])

    def composing_studios(self):
        """A Studio composing a new layout, then one editing a saved layout."""
        template=self.controller.save_profile_template('Saved',SpaceProfile('demo-primary',0,'2x2'))
        for mode in ('new','edit'):
            studio=Studio(self.controller); self.widgets.append(studio)
            if mode=='edit':
                studio.template_id=template.id
                studio._activate_mode('edit');studio.edit_saved()
            else:
                studio._activate_mode('new')
            self.assertEqual(studio.mode,mode)
            yield mode,studio

    def test_one_application_dropped_on_two_tiles_stays_on_both(self):
        for mode,studio in self.composing_studios():
            with self.subTest(mode=mode):
                studio.drop_assignment(0,{'app_id':'editor','window_id':None})
                studio.selected_index=0;studio._pin_changed(True)
                studio.drop_assignment(1,{'app_id':'editor','window_id':2})
                studio.drop_assignment(2,{'app_id':'editor','window_id':3})
                self.assertEqual([(a.app_id,a.window_id,a.pinned) for a in studio.current_profile().assignments[:3]],
                                 [('editor',None,True),('editor',2,False),('editor',3,False)])

    def test_one_window_dropped_twice_moves_to_the_second_tile(self):
        for mode,studio in self.composing_studios():
            with self.subTest(mode=mode):
                for index in (0,1): studio.drop_assignment(index,{'app_id':'editor','window_id':2})
                self.assertEqual(studio.current_profile().assignments[:2],[None,Assignment('editor',2)])

    def test_application_dropped_again_on_its_tile_keeps_the_pin(self):
        for mode,studio in self.composing_studios():
            with self.subTest(mode=mode):
                studio.drop_assignment(0,{'app_id':'editor','window_id':None})
                studio.selected_index=0;studio._pin_changed(True)
                studio.drop_assignment(0,{'app_id':'editor','window_id':2})
                self.assertEqual(studio.current_profile().assignments[0],Assignment('editor',2,True))
                studio.drop_assignment(0,{'app_id':'browser','window_id':None})
                self.assertEqual(studio.current_profile().assignments[0],Assignment('browser'))

    def test_application_dropped_in_the_current_arrangement_leaves_its_placed_window(self):
        from smartgrid.platform.fake import FakeBackend
        from smartgrid.core.models import ApplicationRef, Display, Rect
        backend=FakeBackend([Display('d1','D',Rect(0,0,1920,1080),primary=True)],[],[ApplicationRef('chrome','Chrome')])
        first=backend.add_window('chrome').ref.hwnd
        with tempfile.TemporaryDirectory() as directory:
            controller=Controller(backend,Repository(directory));controller.refresh_apps();controller.start()
            studio=Studio(controller);self.widgets.append(studio)
            def settle():
                deadline=time.monotonic()+5
                while bridge_for(controller).pending and time.monotonic()<deadline:
                    self.app.processEvents();time.sleep(.01)
                self.app.processEvents()
            tiles=lambda:[a and a.window_id for a in controller.draft('d1',0).profile.assignments]
            drop=lambda i:(studio.drop_assignment(i,{'app_id':'chrome','window_id':None}),settle())
            drop(1);self.assertEqual(tiles(),[first,None])
            self.assertEqual(controller.draft('d1',0).profile.assignments[1],Assignment('chrome'))
            # On its own tile the application keeps its window.
            drop(0);self.assertEqual(tiles(),[first,None])
            # A free window is used.
            controller.pause()
            second=backend.add_window('chrome').ref.hwnd;controller.refresh(auto=False)
            drop(1);self.assertEqual(tiles(),[first,second])
            backend.remove_window(second);controller.refresh(auto=False);controller.resume()
            controller.reset_draft('d1',0);drop(1)
            controller.apply_drafts();controller.refresh()
            self.assertEqual(backend.launches,['chrome'])
            self.assertEqual([a.window_id for a in controller.profile('d1',0).assignments][0],first)
            self.assertNotIn(controller.profile('d1',0).assignments[1].window_id,(None,first))
            bridge_for(controller).shutdown();controller.quit()

    def test_cards_of_open_applications_are_clickable(self):
        from smartgrid.core.models import ApplicationRef
        from smartgrid.ui.app import DesktopUI
        ui=DesktopUI(self.controller,self.app);self.settle()
        slots=[dict(display_id='demo-primary',space=0,index=i,rect=self.controller.displays[0].work_area,app_id=app,state=state)
               for i,(app,state) in enumerate((('chrome','NO WINDOW'),('chrome','OPEN ELSEWHERE'),('chrome','CLOSED'),
                   ('chrome','OPENING'),('gone','NO WINDOW'),('gone','OPEN ELSEWHERE'),('gone','CLOSED')))]
        self.controller.apps=[ApplicationRef('chrome','Chrome')]
        self.controller.reserved_slots=lambda:slots
        ui.refresh_cards()
        cards=[ui.cards[('demo-primary',0,i)] for i in range(len(slots))]
        self.assertEqual([c.actionable for c in cards],[True,True,True,False,False,False,False])
        self.assertEqual(cards[0].state,'PINNED · NO WINDOW')
        self.assertEqual(cards[6].state,'PINNED · UNAVAILABLE')
        self.controller.reserved_slots=lambda:[];ui.refresh_cards()
        ui.timer.stop();ui.focus_frame.close();ui.window_actions.close();ui.tray.hide()

    def test_studio_tile_says_no_window_while_the_application_is_open(self):
        from smartgrid.ui.tile_view import TileCard
        from smartgrid.core.models import ApplicationRef
        card=TileCard(0,self.controller.settings);self.widgets.append(card)
        app=ApplicationRef('chrome','Chrome')
        for opened,title in ((True,'PINNED · NO WINDOW'),(False,'PINNED · CLOSED')):
            card.describe(Assignment('chrome',None,True),app,app_open=opened)
            self.assertEqual(card.title,title)
        for state,known,title in (('OPEN ELSEWHERE',True,'OPEN ELSEWHERE'),('OPENING',True,'OPENING'),('NO WINDOW',True,'NO WINDOW'),
                                  ('CLOSED',True,'CLOSED'),('CLOSED',False,'UNAVAILABLE'),('OPEN ELSEWHERE',False,'OPEN ELSEWHERE')):
            # The state decides, not the windows of the display.
            card.describe(Assignment('chrome',None,True),app if known else None,app_open=True,state=state)
            self.assertEqual(card.title,'PINNED · '+title)

    def test_opening_tiles_and_counts_follow_the_launches(self):
        from smartgrid.core.models import ApplicationRef, Display, Rect, SpaceProfile
        from smartgrid.platform.fake import FakeBackend
        with tempfile.TemporaryDirectory() as directory:
            backend=FakeBackend([Display('d1','D',Rect(0,0,1920,1080),primary=True)],[],
                                [ApplicationRef('chrome','Chrome'),ApplicationRef('note','Note')])
            backend.auto_launch=False
            note=backend.add_window('note').ref.hwnd
            controller=Controller(backend,Repository(directory));controller.refresh_apps()
            controller.profiles[('d1',0)]=SpaceProfile('d1',0,assignments=[Assignment('note',note),Assignment('chrome',None,True)])
            controller.start()
            def settle():
                deadline=time.monotonic()+5
                while bridge_for(controller).pending and time.monotonic()<deadline:
                    self.app.processEvents();time.sleep(.01)
                for _ in range(5): self.app.processEvents()
            template=controller.save_profile_template('Saved',SpaceProfile('d1',0,'2x2',assignments=[Assignment('note'),Assignment('chrome')]))
            studio=Studio(controller);self.widgets.append(studio);settle()
            picker=QuickSwitcher(controller);self.widgets.append(picker);settle()
            titles=lambda:[c.title for c in studio.canvas.cards[:2]]
            self.assertEqual(titles()[1],'PINNED · CLOSED')
            self.assertEqual(picker.previews[template.id]['open'],1)
            controller.activate_reserved('d1',0,1);settle();studio.refresh_from_controller();picker.refresh_from_controller();settle()
            self.assertEqual(titles()[1],'PINNED · OPENING')
            # The counts follow without any window having changed.
            self.assertEqual(picker.previews[template.id]['open'],0)
            controller.swap_draft('d1',0,0,1);settle();studio.refresh_from_controller()
            self.assertEqual(titles()[0],'PINNED · OPENING')
            controller.reset_draft('d1',0);settle()
            studio.template_id=template.id;studio._activate_mode('edit');settle()
            self.assertIn('0 open',studio.saved_summary.text())
            controller._cancel_pending();controller._notify();settle();studio.refresh_from_controller();settle()
            self.assertIn('1 open',studio.saved_summary.text())
            bridge_for(controller).shutdown();controller.quit()

    def test_the_switcher_list_stays_where_it_was_scrolled(self):
        from smartgrid.core.models import SpaceProfile
        for i in range(30): self.controller.save_profile_template(f'L{i:02}',SpaceProfile('demo-primary',0,'2x2',assignments=[Assignment('editor')]))
        picker=QuickSwitcher(self.controller);self.widgets.append(picker);picker.show();self.settle()
        bar=picker.list.verticalScrollBar();row=picker.list.currentRow()
        self.assertGreater(bar.maximum(),4)
        for value in (bar.maximum()//2,bar.maximum()):
            bar.setValue(value)
            # One rebuild, then two before the previews are known.
            for rebuilds in (1,2):
                for _ in range(rebuilds):
                    self.controller.backend.add_window('browser');self.controller.refresh()
                    picker.refresh_from_controller()
                self.settle()
                self.assertEqual((bar.value(),picker.list.currentRow()),(value,row))
        # A scroll while the previews are calculated is kept too.
        self.controller.backend.add_window('browser');self.controller.refresh();picker.refresh_from_controller()
        bar.setValue(2);self.settle()
        self.assertEqual(bar.value(),2)
        # The selected layout is deleted: the new selection is shown.
        picker.list.setCurrentRow(1);bar.setValue(bar.maximum())
        self.controller.delete_template(picker.list.currentItem().data(256))
        picker.refresh_from_controller();self.settle()
        self.assertLessEqual(bar.value(),picker.list.currentRow())
        # The selection still scrolls the list into view.
        picker.list.setCurrentRow(picker.list.count()-1)
        self.assertGreater(bar.value(),2)

    def test_an_unpinned_tile_that_opens_says_so(self):
        from smartgrid.ui.tile_view import TileCard
        card=TileCard(0,self.controller.settings);self.widgets.append(card)
        for pending,title,spoken in ((True,'OPENING','opening'),(False,'OPENS ON APPLY','opens on Apply')):
            card.describe(Assignment('chrome'),None,pending=pending)
            self.assertEqual(card.title,title)
            self.assertTrue(card.accessibleName().endswith(spoken))

    def test_studio_tiles_say_the_same_as_the_cards(self):
        from smartgrid.core.models import ApplicationRef, Display, Rect, SpaceProfile, WindowRecord, WindowRef
        from smartgrid.platform.fake import FakeBackend
        def chrome(hwnd,display):
            return WindowRecord(WindowRef(hwnd,hwnd,f'g:{hwnd}'),'chrome','Chrome',Rect(100,100,800,600),display)
        displays=[Display(f'd{i+1}',f'D{i+1}',Rect(1920*i,0,1920,1080),primary=not i) for i in range(2)]
        pin=lambda:Assignment('chrome',None,True)
        cases=(('CLOSED',[],{0:[pin()]}),
               ('NO WINDOW',[chrome(1,'d1')],{0:[Assignment('chrome',1),pin()]}),
               ('OPEN ELSEWHERE',[chrome(1,'d2')],{0:[pin()]}),
               ('OPEN ELSEWHERE',[chrome(1,'d1')],{0:[pin()],1:[Assignment('chrome',1)]}),
               ('OPENING',[],{0:[pin()]}))
        for expected,windows,spaces in cases:
            with self.subTest(expected=expected,windows=len(windows)),tempfile.TemporaryDirectory() as directory:
                backend=FakeBackend(displays,windows,[ApplicationRef('chrome','Chrome')]);backend.auto_launch=False
                controller=Controller(backend,Repository(directory));controller.refresh_apps();controller.running=True
                for space,assignments in spaces.items():
                    controller.profiles[('d1',space)]=SpaceProfile('d1',space,assignments=assignments)
                if expected=='OPENING': controller.activate_reserved('d1',0,0)
                cards=[s for s in controller.reserved_slots() if s['display_id']=='d1']
                self.assertEqual([s['state'] for s in cards],[expected])
                studio=Studio(controller);self.widgets.append(studio)
                studio.display_id,studio.space='d1',0
                studio.refresh_from_controller();self.app.processEvents()
                self.assertEqual(studio.canvas.cards[cards[0]['index']].title,'PINNED · '+expected)
                bridge_for(controller).shutdown();controller.quit()

    def test_auto_five_windows_convert_to_full_custom_partition(self):
        studio=Studio(self.controller); self.widgets.append(studio)
        profile=self.controller.draft('demo-primary',0).profile
        profile.assignments=[Assignment('editor') for _ in range(5)]
        studio._ensure_custom(profile)
        self.assertTrue(valid_tiles(profile.tiles))
        self.assertEqual(len(profile.tiles),6)

    def test_quick_switcher_effects_and_template_render(self):
        self.controller.set_assignment('demo-primary',0,0,Assignment('editor',2,True))
        profile=self.controller.draft('demo-primary',0).profile
        template=self.controller.save_profile_template('Work',profile)
        picker=QuickSwitcher(self.controller); self.widgets.append(picker)
        picker.show(); self.settle()
        self.assertEqual(sum(bool(picker.list.item(i).data(256)) for i in range(picker.list.count())),1)
        self.assertIn(template.id,picker.previews)

    def test_visual_artifact(self):
        self.controller.start()
        studio=Studio(self.controller); self.widgets.append(studio)
        studio.resize(1120,760); studio.show(); self.settle()
        screenshot=Path(self.temp.name)/'studio.png'
        self.assertTrue(studio.grab().save(str(screenshot)))

    def test_application_lifetime_tray_commands_and_reserved_cards(self):
        from smartgrid.ui.app import DesktopUI
        ui=DesktopUI(self.controller,self.app)
        self.settle()
        self.assertFalse(ui.windows)
        self.assertFalse(self.controller.running)
        self.assertFalse(self.controller.backend.operations)
        ui.open('studio')
        self.widgets.extend(ui.windows.values())
        self.settle()
        self.assertTrue(ui.windows['studio'].isVisible())
        self.assertFalse(self.controller.running)
        ui.toggle.trigger()
        self.settle()
        self.assertTrue(self.controller.running)
        ui.toggle.trigger()
        self.settle()
        self.assertFalse(self.controller.running)
        self.assertEqual(self.controller.status,'Tiling off — windows left in place.')
        ui.timer.stop()
        ui.focus_frame.close()
        ui.window_actions.close()
        ui.tray.hide()

    def test_tray_menu_ends_with_a_plain_quit_and_has_no_windows_tools(self):
        from smartgrid.ui.app import DesktopUI
        ui=DesktopUI(self.controller,self.app);self.settle()
        self.addCleanup(lambda:(ui.timer.stop(),ui.focus_frame.close(),ui.window_actions.close(),ui.tray.hide()))
        ui.prepare_menu()
        actions=ui.menu.actions();texts=[a.text() for a in actions]
        self.assertEqual(texts[-1],'Quit');self.assertTrue(actions[-2].isSeparator())
        self.assertEqual(texts[-4:-2],['Preferences','Open Windows Recycle Bin'])
        submenus=[a.menu().title() for a in actions if a.menu()]
        self.assertNotIn('Windows tools',submenus)
        self.assertFalse([t for t in texts if 'restore' in t.lower() or t.startswith('Stop')])
        self.assertFalse(hasattr(ui,'stop_action'))

    def test_quit_leaves_every_window_in_place(self):
        from smartgrid.ui.app import DesktopUI
        ui=DesktopUI(self.controller,self.app);self.settle()
        self.addCleanup(lambda:(ui.timer.stop(),ui.focus_frame.close(),ui.window_actions.close(),ui.tray.hide()))
        self.controller.start();self.settle()
        backend=self.controller.backend
        before=dict(backend.windows);backend.operations.clear()
        quits=[];self.app.quit,quit=lambda:quits.append(1),self.app.quit
        self.addCleanup(lambda:setattr(self.app,'quit',quit))
        ui.request_quit()
        for _ in range(100):
            if quits: break
            self.settle()
        self.assertTrue(quits);self.assertTrue(self.controller._closed)
        self.assertEqual(backend.windows,before)
        self.assertFalse([o for o in backend.operations if o[0] in ('restore','place','show','minimize')])

    def _tray_toggle_ui(self):
        from smartgrid.ui.app import DesktopUI
        ui=DesktopUI(self.controller,self.app);self.settle()
        self.addCleanup(lambda:(ui.timer.stop(),ui.focus_frame.close(),ui.window_actions.close(),ui.tray.hide()))
        self.controller.start();self.settle()
        backend=self.controller.backend
        hwnd=self.controller.profile('demo-primary',0).assignments[0].window_id
        backend.focus(hwnd);self.settle()
        ui._refresh_focus()
        self.assertEqual(ui._last_app_window.hwnd,hwnd)
        return ui,backend,hwnd

    def _tray_toggle(self,ui,backend):
        # Opening the tray menu puts the taskbar in the foreground.
        backend.foreground_hwnd=None
        ui.prepare_menu()
        backend.operations.clear()
        ui.dispatch('toggle');self.settle()
        return [op for op in backend.operations if op[0] in ('focus','activate','show')]

    def test_tray_toggle_on_refocuses_the_remembered_window(self):
        ui,backend,hwnd=self._tray_toggle_ui()
        self.assertEqual(self._tray_toggle(ui,backend),[])
        self.assertFalse(self.controller.running)
        self.assertEqual(self._tray_toggle(ui,backend),[('activate',hwnd)])
        self.assertTrue(self.controller.running and not self.controller.paused)
        self.assertEqual(backend.foreground(),hwnd)

    def test_tray_toggle_on_skips_a_closed_minimized_or_ineligible_window(self):
        from dataclasses import replace
        ui,backend,hwnd=self._tray_toggle_ui()
        self.assertEqual(self._tray_toggle(ui,backend),[])
        original=backend.windows[hwnd]
        backend.windows[hwnd]=replace(original,state='minimized')
        self.assertEqual(self._tray_toggle(ui,backend),[])
        self.assertTrue(self.controller.running)
        self.assertEqual(self._tray_toggle(ui,backend),[])
        backend.windows[hwnd]=replace(original,eligible=False)
        self.assertEqual(self._tray_toggle(ui,backend),[])
        self.assertTrue(self.controller.running)
        self.assertEqual(self._tray_toggle(ui,backend),[])
        del backend.windows[hwnd]
        self.assertEqual(self._tray_toggle(ui,backend),[])
        self.assertTrue(self.controller.running)

    def test_tray_toggle_on_keeps_a_maximized_floating_window_maximized(self):
        from dataclasses import replace
        ui,backend,hwnd=self._tray_toggle_ui()
        self.assertEqual(self._tray_toggle(ui,backend),[])
        self.controller.settings.excluded_apps.append(backend.windows[hwnd].app_id)
        backend.windows[hwnd]=replace(backend.windows[hwnd],state='maximized')
        self.assertEqual(self._tray_toggle(ui,backend),[('activate',hwnd)])
        self.assertEqual(backend.windows[hwnd].state,'maximized')

    def test_tray_toggle_on_leaves_focus_alone_while_a_smartgrid_window_is_open(self):
        ui,backend,hwnd=self._tray_toggle_ui()
        self.assertEqual(self._tray_toggle(ui,backend),[])
        ui.open('preferences');self.settle()
        self.assertEqual(self._tray_toggle(ui,backend),[])
        self.assertTrue(self.controller.running)
        ui.windows['preferences'].close()

    def test_gesture_beat_runs_only_while_a_window_is_held(self):
        from smartgrid.ui.app import DesktopUI
        ui=DesktopUI(self.controller,self.app);self.settle()
        self.assertFalse(ui.drive_timer.isActive())
        self.controller.start();self.settle()
        hwnd=self.controller.profile('demo-primary',0).assignments[0].window_id
        self.controller.preview_driven=True
        self.controller._handle_event({'type':'move_start','hwnd':hwnd})
        self.settle()
        self.assertTrue(ui.drive_timer.isActive())
        self.controller._handle_event({'type':'move_end','hwnd':hwnd})
        deadline=time.monotonic()+2
        while ui.drive_timer.isActive() and time.monotonic()<deadline:
            self.app.processEvents();time.sleep(.005)
        self.assertFalse(ui.drive_timer.isActive())
        self.assertIsNone(ui.drive_stats)
        ui.timer.stop();ui.focus_frame.close();ui.window_actions.close();ui.tray.hide()

    def test_resize_then_drop_swap_through_the_ui_beat(self):
        from dataclasses import replace
        from smartgrid.core.models import Rect
        from smartgrid.ui.app import DesktopUI
        ui=DesktopUI(self.controller,self.app);self.settle()
        self.controller.start();self.settle()
        controller,backend=self.controller,self.controller.backend
        controller.preview_driven=True
        profile=controller.profile('demo-primary',0)
        h1,h2=profile.assignments[0].window_id,profile.assignments[1].window_id
        def pump(seconds):
            end=time.monotonic()+seconds
            while time.monotonic()<end:
                self.app.processEvents();time.sleep(.005)
        kind={'k':'resize'};backend.gesture_kind=lambda h:kind['k']
        r1=backend.windows[h1].rect;backend.cursor=(r1.right,r1.y+100)
        controller._enqueue_event({'type':'move_start','hwnd':h1});pump(.1)
        self.assertTrue(ui.drive_timer.isActive())
        backend.cursor=(r1.right-150,r1.y+100)
        backend.windows[h1]=replace(backend.windows[h1],rect=replace(r1,width=r1.width-150));pump(.1)
        self.assertTrue(controller.preview_rectangles)
        controller._enqueue_event({'type':'move_end','hwnd':h1});pump(.3)
        self.assertTrue(profile.resize_tiles);self.assertFalse(ui.drive_timer.isActive())
        kind['k']='move'
        r1,r2=backend.windows[h1].rect,backend.windows[h2].rect
        backend.cursor=(r1.x+50,r1.y+10)
        controller._enqueue_event({'type':'move_start','hwnd':h1});pump(.1)
        self.assertTrue(ui.drive_timer.isActive())
        backend.cursor=(r2.x+r2.width//2,r2.y+10)
        backend.windows[h1]=replace(backend.windows[h1],rect=Rect(r2.x+r2.width//2-50,r2.y,r1.width,r1.height));pump(.1)
        self.assertTrue(controller.drag_guide and controller.drag_guide[2].startswith('Swap'))
        controller._enqueue_event({'type':'move_end','hwnd':h1});pump(.3)
        self.assertEqual([a.window_id for a in profile.assignments][:2],[h2,h1])
        self.assertFalse(ui.drive_timer.isActive())
        ui.timer.stop();ui.focus_frame.close();ui.window_actions.close();ui.tray.hide()

    def test_no_focus_outline_where_a_closed_window_stood(self):
        from smartgrid.ui.app import DesktopUI
        ui=DesktopUI(self.controller,self.app);self.settle()
        self.controller.start();self.settle()
        controller,backend=self.controller,self.controller.backend
        try:
            backend.is_fake=False
            hwnd=controller._last_border
            self.assertTrue(hwnd)
            ui._refresh_frame();ui._refresh_frame()
            self.assertTrue(ui.focus_frame.isVisible())
            # Closed, the runtime has not rescanned yet: its record is still there.
            del backend.windows[hwnd]
            ui._refresh_frame()
            self.assertFalse(ui.focus_frame.isVisible())
            # An arrangement starting hides the outline without waiting for the timer.
            backend.windows={w.ref.hwnd:w for w in controller.windows}
            ui._refresh_frame();ui._refresh_frame()
            self.assertTrue(ui.focus_frame.isVisible())
            controller._notify_placing();self.app.processEvents()
            self.assertFalse(ui.focus_frame.isVisible())
            controller._placing=1
            ui._refresh_frame();ui._refresh_frame()
            self.assertFalse(ui.focus_frame.isVisible())
            controller._placing=0
            ui._refresh_frame()
            self.assertTrue(ui.focus_frame.isVisible())
        finally:
            backend.is_fake=True
            ui.timer.stop();ui.focus_frame.close();ui.window_actions.close();ui.tray.hide()

    def test_screen_mapping_does_not_depend_on_monitor_names(self):
        from smartgrid.ui.app import DesktopUI
        ui=DesktopUI(self.controller,self.app);self.settle()
        display=self.controller.displays[0]
        self.assertIsNotNone(ui._screen(display))
        ui.tray.hide()

    def test_preview_scales_physical_padding_and_complete_auto_grid(self):
        studio=Studio(self.controller); self.widgets.append(studio)
        profile=self.controller.draft('demo-primary',0).profile
        profile.assignments=[Assignment('editor') for _ in range(5)]
        studio.refresh_from_controller()
        self.assertEqual(len(studio.canvas.cards),6)
        studio.canvas.resize(600,400)
        studio.canvas._layout_cards()
        # Gap in the preview is the desktop gap scaled to the preview, never 8 raw Qt pixels.
        r=studio.canvas.rectangles
        self.assertLessEqual(r[1].x-r[0].right,4)

    def test_partial_placement_is_reported_as_an_error(self):
        from smartgrid.core.commands import ApplyResult
        studio=Studio(self.controller); self.widgets.append(studio)
        messages=[]
        studio.show_error=messages.append
        studio._applied(ApplyResult(failures={2:'Placement refused'}))
        self.assertTrue(messages)
        self.assertIn('Partially',messages[0])

    def test_controller_error_is_shown_once_and_taken_down_when_dropped(self):
        studio=Studio(self.controller); self.widgets.append(studio)
        shown=[];original=studio.show_error
        studio.show_error=lambda text:(shown.append(text),original(text))
        self.controller.last_error='Windows refused the window action.'
        studio.refresh_from_controller();studio.refresh_from_controller()
        self.assertEqual(shown,['Windows refused the window action.'])
        self.assertFalse(studio.message.isHidden())
        self.controller.last_error=''
        studio.refresh_from_controller()
        self.assertTrue(studio.message.isHidden())

    def test_library_skips_hidden_helper_windows_and_preserves_unchanged_items(self):
        from smartgrid.core.models import WindowRecord,WindowRef,Rect
        for hwnd in range(100,1100):
            self.controller.backend.windows[hwnd]=WindowRecord(WindowRef(hwnd,hwnd,str(hwnd)),'helper',
                'System helper',Rect(0,0,1,1),'demo-primary',eligible=False,exclusion_reason='Not visible')
        self.controller.refresh(auto=False)
        studio=Studio(self.controller);self.widgets.append(studio)
        library=studio.library
        self.assertEqual(library.windows.count(),0)
        library.section_buttons[0].setChecked(True)
        self.assertEqual(library.windows.count(),4)
        original=library.windows.item(0)
        library.windows.setCurrentItem(original)
        library.refresh_from_controller()
        self.assertIs(library.windows.item(0),original)
        self.assertIs(library.windows.currentItem(),original)

    def test_open_window_rows_name_the_application_and_its_identifier(self):
        from smartgrid.core.models import ApplicationRef,Display,Rect,WindowRecord,WindowRef
        from smartgrid.platform.fake import FakeBackend
        listed=r'exe:c:\program files\microsoft vs code\code.exe'
        other=r'exe:c:\users\me\appdata\local\programs\cursor\code.exe'
        with tempfile.TemporaryDirectory() as directory:
            backend=FakeBackend([Display('d1','Main',Rect(0,0,1920,1080),primary=True)],
                [WindowRecord(WindowRef(1,1,'g1'),listed,'notes.md',Rect(0,0,800,600),'d1'),
                 WindowRecord(WindowRef(2,2,'g2'),other,'notes.md',Rect(0,0,800,600),'d1')],
                [ApplicationRef(listed,'Visual Studio Code')])
            backend.apps.pop(other)
            controller=Controller(backend,Repository(directory));controller.refresh_apps();controller.start()
            try:
                self.assertNotIn(other,{a.id for a in controller.apps})
                studio=Studio(controller);self.widgets.append(studio)
                library=studio.library
                library.section_buttons[0].setChecked(True);library.refresh_from_controller()
                rows={library.windows.item(i).data(0x100)['app_id']:library.windows.item(i) for i in range(library.windows.count())}
                self.assertEqual(set(rows),{listed,other})
                first,second=rows[listed].text().split('\n')
                self.assertTrue(first.startswith('Visual Studio Code'))
                self.assertIn('notes.md',first)
                self.assertIn(listed,second)
                self.assertIn(library.location(controller.windows[0]) if library.location else 'Main',second)
                self.assertIn(other,rows[other].text().split('\n')[1])
                self.assertIn(listed,rows[listed].toolTip())
                self.assertIn('Visual Studio Code',rows[listed].toolTip())
                library.search.setText('programs\\cursor');library.refresh_from_controller()
                self.assertEqual(library.windows.count(),1)
                self.assertEqual(library.windows.item(0).data(0x100)['app_id'],other)
                tips=[card.toolTip() for card in studio.canvas.cards]
                self.assertTrue(any(listed in tip for tip in tips))
                self.assertTrue(any(other in tip for tip in tips))
            finally:
                bridge_for(controller).shutdown();controller.quit()

    def test_library_remembers_each_search_and_does_not_rebuild_hidden_catalogue(self):
        studio=Studio(self.controller);self.widgets.append(studio)
        library=studio.library
        library.search.setText('terminal')
        library.refresh_from_controller()
        library.tabs.setCurrentIndex(1);self.settle()
        self.assertEqual(library.search.text(),'')
        library.search.setText('editor')
        library.refresh_from_controller()
        original=library.apps.item(0)
        self.assertIsNotNone(original)
        library.tabs.setCurrentIndex(0)
        self.assertEqual(library.search.text(),'terminal')
        library.refresh_from_controller()
        self.assertIs(library.apps.item(0),original)
        library.tabs.setCurrentIndex(1)
        self.assertEqual(library.search.text(),'editor')
        self.assertIs(library.apps.item(0),original)

    def test_studio_activation_then_deactivation_leaves_the_windows_in_their_tiles(self):
        original={h:w.rect for h,w in self.controller.backend.windows.items()}
        studio=Studio(self.controller);self.widgets.append(studio)
        studio.show()
        studio.toggle_button.click()
        self.settle()
        self.assertTrue(self.controller.running)
        self.assertEqual(len(self.controller.last_result.placed),4)
        self.assertEqual(studio.toggle_button.text(),'Tiling')
        tiled={h:w.rect for h,w in self.controller.backend.windows.items()}
        self.assertNotEqual(tiled,original)
        studio.toggle_button.click()
        self.settle()
        self.assertFalse(self.controller.running)
        self.assertEqual({h:w.rect for h,w in self.controller.backend.windows.items()},tiled)

    def test_current_preview_matches_adaptive_desktop_and_new_template_stays_independent(self):
        self.controller.profile('demo-primary',0).preset='5x5'
        self.controller.start()
        studio=Studio(self.controller);self.widgets.append(studio)
        studio.show();self.settle()
        self.assertEqual(studio.canvas.effective_preset,'2x2')
        self.assertEqual(len(studio.canvas.cards),4)
        self.assertFalse(studio.preset_combo.isVisible())
        studio.mode_combo.setCurrentIndex(studio.mode_combo.findData('new'))
        studio.drop_assignment(0,{'app_id':'editor'})
        self.settle()
        studio.mode_combo.setCurrentIndex(0)
        studio.mode_combo.setCurrentIndex(studio.mode_combo.findData('new'))
        self.assertEqual(studio.current_profile().assignments[0].app_id,'editor')
        self.assertTrue(studio.preset_strip.isVisible())
        self.assertFalse(studio.preset_combo.isVisible())

    def test_template_capacity_cannot_hide_assignments_and_custom_starts_with_one_tile(self):
        studio=Studio(self.controller);self.widgets.append(studio)
        studio.mode_combo.setCurrentIndex(studio.mode_combo.findData('new'))
        studio.drop_assignment(3,{'app_id':'editor'})
        self.settle()
        studio.preset_combo.setCurrentIndex(studio.preset_combo.findData('1x1'))
        self.assertEqual(studio.current_profile().preset,'2x2')
        self.assertIsNotNone(studio.current_profile().assignments[3])
        studio.clear_tile(3);self.settle()
        studio.preset_combo.setCurrentIndex(studio.preset_combo.findData('custom'))
        self.assertEqual(len(studio.current_profile().tiles),1)
        self.assertTrue(valid_tiles(studio.current_profile().tiles))

    def test_quick_switcher_search_cannot_restore_hidden_selection(self):
        from smartgrid.core.models import SpaceProfile,Tile
        self.controller.save_profile_template('Work',SpaceProfile('demo-primary',0,preset='2x2'))
        self.controller.save_profile_template('Reading',SpaceProfile('demo-primary',0,preset='custom',tiles=[Tile('all',0,0,1,1)]))
        picker=QuickSwitcher(self.controller);self.widgets.append(picker)
        picker.show();self.settle()
        self.assertEqual(picker.list.item(1).data(256),self.controller.templates[1].id)
        picker.search.setText('work')
        self.assertIn('Work',picker.list.currentItem().text())
        picker.search.setText('missing')
        self.assertFalse(picker.restore.isEnabled())
        operations=len(self.controller.backend.operations)
        picker.restore_selected();self.settle()
        self.assertEqual(len(self.controller.backend.operations),operations)
        picker.search.clear()
        self.assertFalse(picker.list.currentItem().isHidden())

    def test_template_restore_uses_open_hide_policy_and_preserves_other_drafts(self):
        self.controller.start()
        self.controller.set_assignment('demo-primary',1,0,Assignment('editor',None,True))
        studio=Studio(self.controller);self.widgets.append(studio)
        studio.mode_combo.setCurrentIndex(studio.mode_combo.findData('new'))
        studio.drop_assignment(0,{'app_id':'editor','window_id':2});self.settle()
        studio.apply();self.settle()
        self.assertEqual(self.controller.last_result.placed,[2])
        self.assertEqual(len(self.controller.last_result.hidden),3)
        self.assertTrue(self.controller.draft('demo-primary',1).dirty)

    def test_arrange_updates_clean_studio_draft_and_does_not_hide_failure(self):
        studio=Studio(self.controller);self.widgets.append(studio)
        picker=QuickSwitcher(self.controller);self.widgets.append(picker)
        self.settle()
        self.controller.backend.failures.add(2)
        picker.show();picker.arrange_open();self.settle()
        self.assertTrue(picker.isVisible())
        self.assertIn('failed',picker.message.text())
        self.assertEqual(self.controller.draft('demo-primary',0).profile.assignments,
                         self.controller.profile('demo-primary',0).assignments)
        self.assertEqual(len(studio.canvas.cards),4)

    def shortcut_editor(self):
        from PySide6.QtGui import QKeySequence
        from smartgrid.ui.widgets import ShortcutEditor
        editor=ShortcutEditor(QKeySequence('Ctrl+Alt+F'),'Float focused window');self.widgets.append(editor)
        states=[];editor.recordingChanged.connect(states.append)
        editor.show();self.app.processEvents()
        return editor,states

    def text(self,editor):
        from PySide6.QtGui import QKeySequence
        return editor.keySequence().toString(QKeySequence.SequenceFormat.PortableText)

    def test_shortcut_recorder_says_when_it_records_and_can_be_left(self):
        from PySide6.QtCore import Qt,QEvent
        from PySide6.QtGui import QKeyEvent,QFocusEvent
        editor,states=self.shortcut_editor()
        press=lambda key,modifiers=Qt.KeyboardModifier.NoModifier:editor.eventFilter(
            editor.record_button,QKeyEvent(QEvent.Type.KeyPress,key,modifiers))
        editor.record_button.click()
        self.assertEqual((editor.recording,states,editor.record_button.toolTip()),(True,[True],'Stop recording'))
        # The stop button stops; it does not start again.
        editor.record_button.click()
        self.assertEqual((editor.recording,states),(False,[True,False]))
        self.assertEqual(editor.record_button.toolTip(),'Record float focused window')
        # Tab leaves the recorder: it is not swallowed, and nothing is recorded after it.
        for key in (Qt.Key.Key_Tab,Qt.Key.Key_Backtab):
            editor.record_button.click()
            self.assertFalse(press(key))
            self.assertFalse(editor.recording)
            self.assertFalse(press(Qt.Key.Key_Q,Qt.KeyboardModifier.ControlModifier))
            self.assertEqual(self.text(editor),'Ctrl+Alt+F')
        # So does the focus going elsewhere, or the window closing.
        editor.record_button.click()
        self.assertFalse(editor.eventFilter(editor.record_button,QFocusEvent(QEvent.Type.FocusOut)))
        self.assertFalse(editor.recording)
        editor.record_button.click();editor.hide()
        self.assertFalse(editor.recording)
        self.assertEqual(states[-2:],[True,False]);self.assertEqual(len(states)%2,0)
        # A combination is still recorded, and ends the recording.
        editor.show();editor.record_button.click()
        self.assertTrue(press(Qt.Key.Key_K,Qt.KeyboardModifier.ControlModifier|Qt.KeyboardModifier.AltModifier))
        self.assertEqual((self.text(editor),editor.recording,states[-1]),('Ctrl+Alt+K',False,False))

    def test_preferences_suspend_the_shortcuts_while_recording(self):
        calls=[]
        self.controller.suspend_hotkeys=calls.append
        prefs=Preferences(self.controller);self.widgets.append(prefs)
        prefs.show();self.app.processEvents()
        prefs.hotkeys['float'].record_button.click();self.settle()
        self.assertEqual(calls,[True])
        prefs.reject();self.settle()
        self.assertEqual(calls,[True,False])

    def test_typed_shortcut_is_read_as_written_or_refused_aloud(self):
        editor,_=self.shortcut_editor()
        changes=[];editor.keySequenceChanged.connect(changes.append)
        for typed,expected in [('ctrl+alt+k','Ctrl+Alt+K'),('Control + Alt + K','Ctrl+Alt+K'),('win+k','Meta+K'),
                               ('Windows+K','Meta+K'),('Super+Shift+F5','Meta+Shift+F5'),('Ctrl+Alt+Left','Ctrl+Alt+Left'),('','')]:
            editor.entry_error.show()
            editor.edit_button.menu().aboutToShow.emit()
            self.assertTrue(editor.entry_error.isHidden())
            editor.entry.setText(typed);editor._commit()
            self.assertEqual(self.text(editor),expected,typed)
            self.assertTrue(editor.entry_error.isHidden(),typed)
        editor.setKeySequence(editor._typed('Ctrl+Alt+F'))
        count=len(changes)
        # Not saved as "Off" without a word.
        for typed in ('garbage','Hyper+K','Ctrl+Alt+','Ctrl+Alt+PageUp','Ctrl+K, Ctrl+B'):
            editor.entry.setText(typed);editor._commit()
            self.assertEqual(self.text(editor),'Ctrl+Alt+F',typed)
            self.assertFalse(editor.entry_error.isHidden(),typed)
        self.assertEqual(len(changes),count)
        self.assertIn('Ctrl+Alt+T',editor.entry_error.text())

    def test_a_rule_changed_keeps_its_row_in_view_with_the_keyboard(self):
        from smartgrid.core.models import ApplicationRef
        from PySide6.QtCore import Qt
        self.controller.apps=[ApplicationRef(f'exe:app{i:02}.exe',f'App {i:02}') for i in range(60)]
        prefs=Preferences(self.controller);self.widgets.append(prefs)
        prefs._apps_loaded=True;prefs.show();prefs.tabs.setCurrentIndex(1);prefs.refresh_rules();self.app.processEvents()
        def row(app_id):
            for i in range(prefs.rules.topLevelItemCount()):
                group=prefs.rules.topLevelItem(i)
                for j in range(group.childCount()):
                    if group.child(j).data(0,Qt.ItemDataRole.UserRole)==app_id: return group,group.child(j)
        for state,group_name in [(Qt.CheckState.Checked,'Configured'),(Qt.CheckState.Unchecked,'Other')]:
            _,item=row('exe:app45.exe');item.setExpanded(True)
            prefs.rules.setCurrentItem(item.child(0));prefs.rules.scrollToItem(item.child(0));self.app.processEvents()
            item.child(0).setCheckState(0,state)
            for _ in range(5): self.app.processEvents()
            group,item=row('exe:app45.exe')
            self.assertTrue(group.text(0).startswith(group_name))
            self.assertTrue(item.isExpanded())
            self.assertIs(prefs.rules.currentItem(),item.child(0))
            self.assertTrue(prefs.rules.viewport().rect().contains(prefs.rules.visualItemRect(item.child(0))),group_name)

    def test_the_palette_opens_on_a_click_or_a_rest_not_on_a_pass(self):
        from smartgrid.ui.window_actions import WindowActions,HANDLE_HOVER_MS
        actions=WindowActions();self.widgets.append(actions)
        actions.duration=0;actions.handle.setProperty('available',True);actions.show_handle()
        # The pointer crosses the handle: nothing opens under it.
        actions.handle.entered.emit()
        self.assertTrue(actions.hover_timer.isActive());self.assertEqual(actions.hover_timer.interval(),HANDLE_HOVER_MS)
        self.assertFalse(actions.isVisible())
        actions.handle.left.emit()
        self.assertFalse(actions.hover_timer.isActive());self.assertFalse(actions.isVisible())
        # It rests there.
        actions.handle.entered.emit();actions.hover_timer.timeout.emit()
        self.assertTrue(actions.isVisible());self.assertFalse(actions.handle.isVisible())
        actions.collapse();self.assertTrue(actions.handle.isVisible())
        # A click opens at once, and a pending rest does not open it again later.
        actions.handle.entered.emit();actions.handle.click()
        self.assertTrue(actions.isVisible());self.assertFalse(actions.hover_timer.isActive())
        actions.handle.entered.emit();actions.dismiss()
        self.assertFalse(actions.hover_timer.isActive())

    def test_palette_and_menu_offer_no_float_for_an_always_floating_application(self):
        from dataclasses import replace
        from smartgrid.ui.window_actions import WindowActions
        actions=WindowActions();self.widgets.append(actions)
        button=actions.buttons['float']
        actions.set_state(True,False,True)
        self.assertFalse(button.isEnabled())
        self.assertEqual((button.tooltip,button.accessibleName()),('Always floating (app rule)',)*2)
        actions.set_state(True,False)
        self.assertTrue(button.isEnabled());self.assertEqual(button.tooltip,'Tile window')
        actions.set_state(False,False)
        self.assertEqual(button.tooltip,'Float window')
        from smartgrid.ui.app import DesktopUI
        self.controller.start()
        window=next(w for w in self.controller.windows if w.eligible and w.state=='normal')
        ui=DesktopUI(self.controller,self.app)
        try:
            self.controller.backend.foreground_hwnd=window.ref.hwnd
            ui.refresh();self.assertTrue(ui.float_action.isEnabled())
            self.controller.update_settings(replace(self.controller.settings,excluded_apps=[window.app_id]))
            ui.refresh();self.assertFalse(ui.float_action.isEnabled())
        finally:
            ui.timer.stop();ui.focus_frame.close();ui.window_actions.close();ui.tray.hide()

    def test_pinned_tiles_of_a_dense_grid_keep_a_pin_mark(self):
        from PySide6.QtGui import QColor
        from smartgrid.ui.tile_view import TileCard
        def marked(card):
            image=card.grab().toImage();mark=QColor(TileCard.PIN_MARK).rgb()
            return any(image.pixel(x,y)==mark for x in range(image.width()//2,image.width()) for y in range(image.height()))
        studio=Studio(self.controller); self.widgets.append(studio)
        studio.show();studio.resize(650,500)
        self.controller.set_preset('demo-primary',0,'5x5')
        for index in range(25):
            self.controller.set_assignment('demo-primary',0,index,Assignment('editor',None,index!=24))
        studio.refresh_from_controller();self.settle()
        cards=studio.canvas.cards
        self.assertEqual(len(cards),25)
        self.assertLess(cards[0].height(),100)
        for card in cards[:24]: self.assertTrue(marked(card),card.index)
        self.assertFalse(marked(cards[24]))

    def test_pinned_cards_stay_readable_on_a_white_wallpaper(self):
        from PySide6.QtCore import QPoint
        from PySide6.QtGui import QColor,QImage,QPainter
        from smartgrid.ui.guides import PinPlaceholder,CARD_NAME,CARD_STATE
        def luminance(color):
            linear=lambda v:v/12.92 if v<=.04045 else ((v+.055)/1.055)**2.4
            return .2126*linear(color.redF())+.7152*linear(color.greenF())+.0722*linear(color.blueF())
        def contrast(a,b):
            high,low=sorted((luminance(a),luminance(b)),reverse=True)
            return (high+.05)/(low+.05)
        card=PinPlaceholder();self.widgets.append(card)
        card.resize(300,200)
        for hover in (False,True):
            card.describe(None,'Editor','PINNED · CLOSED',True);card.hover=hover
            image=QImage(card.size(),QImage.Format.Format_ARGB32_Premultiplied);image.fill(QColor('white'))
            painter=QPainter(image);card.render(painter,QPoint());painter.end()
            fill=image.pixelColor(20,20)
            self.assertGreaterEqual(contrast(CARD_NAME,fill),4.5,hover)
            self.assertGreaterEqual(contrast(CARD_STATE,fill),4.5,hover)

    def test_swap_arrow_is_dark_on_a_light_accent(self):
        from PySide6.QtCore import QRect
        from PySide6.QtGui import QColor
        from smartgrid.ui.focus_frame import FocusFrame,BADGE
        from smartgrid.ui.theme import accent_text
        self.assertEqual([accent_text(c) for c in ('#f8e45c','#8ce8c3','#0078d4','#a51d2d')],['#10241c','#10241c','#ffffff','#ffffff'])
        frame=FocusFrame();self.widgets.append(frame)
        for accent,dark in (('#f8e45c',True),('#1a5fb4',False)):
            frame.color=accent;frame.emphasized=True
            frame.setGeometry(QRect(0,0,400,300));frame.arrows=[('right',True,200,150)]
            image=frame.grab().toImage()
            badge=[image.pixelColor(x,y) for x in range(200-BADGE//2+3,200+BADGE//2-3) for y in range(150-BADGE//2+3,150+BADGE//2-3)]
            glyph=min(badge,key=lambda c:c.lightness()) if dark else max(badge,key=lambda c:c.lightness())
            self.assertLess(glyph.lightness(),90) if dark else self.assertGreater(glyph.lightness(),200)

    def test_keyboard_focus_shows_on_a_checked_chip_and_a_selected_tile(self):
        from PySide6.QtWidgets import QPushButton,QWidget,QVBoxLayout
        from smartgrid.ui.theme import studio_settings
        from smartgrid.ui.tile_view import TileCard
        for settings in (studio_settings(self.controller.settings),self.controller.settings):
            host=QWidget();self.widgets.append(host);layout=QVBoxLayout(host)
            apply_theme(settings,target=host)
            chip,other=QPushButton('Space 1'),QPushButton('Space 2')
            chip.setCheckable(True);chip.setChecked(True);layout.addWidget(chip);layout.addWidget(other)
            host.show();host.activateWindow();other.setFocus();self.app.processEvents()
            without=chip.grab().toImage()
            chip.setFocus();self.app.processEvents()
            self.assertTrue(chip.hasFocus())
            self.assertNotEqual(chip.grab().toImage(),without,settings.theme)
        host=QWidget();self.widgets.append(host);layout=QVBoxLayout(host)
        card=TileCard(0,studio_settings(self.controller.settings));card.setMinimumSize(200,120);card.is_selected=True
        other=QPushButton('x');layout.addWidget(card);layout.addWidget(other)
        host.show();host.activateWindow();other.setFocus();self.app.processEvents()
        without=card.grab().toImage()
        card.setFocus();self.app.processEvents()
        self.assertTrue(card.hasFocus())
        self.assertNotEqual(card.grab().toImage(),without)

    def test_naming_rows_keep_the_grid_and_footer_in_the_window(self):
        profile=self.controller.draft('demo-primary',0).profile
        self.controller.save_profile_template('Work',profile)
        studio=Studio(self.controller);self.widgets.append(studio)
        studio.show();self.settle()
        def top(widget): return widget.mapTo(studio,widget.rect().topLeft()).y()
        def bottom(widget): return widget.mapTo(studio,widget.rect().bottomLeft()).y()
        screen=studio.screen().availableGeometry()
        def fits(step):
            for _ in range(10): self.app.processEvents()
            need=studio._needed_height()
            if studio.height()<screen.height()-24: self.assertLessEqual(need,studio.height(),step)
            else:
                # The window cannot grow any more: the saved list gives the rest.
                self.assertLessEqual(studio.minimumSizeHint().height(),studio.height(),step)
            self.assertLessEqual(studio.height(),screen.height()-24,step)
            self.assertGreaterEqual(studio.canvas.minimumHeight(),120,step)
            self.assertGreaterEqual(studio.canvas.height(),studio.canvas.minimumHeight(),step)
            below=next(w for w in (studio.name_row,studio.replace_row,studio.save_button) if w.isVisible())
            self.assertLess(bottom(studio.canvas),top(below),step)
            self.assertTrue(studio.save_button.isVisible(),step)
            self.assertLess(bottom(studio.name_row),top(studio.save_button),step)
            self.assertLess(bottom(studio.save_button),studio.height(),step)
        def naming(mode):
            above=top(studio.canvas)
            fits(mode)
            studio.save_template();self.assertTrue(studio.name_row.isVisible(),mode);fits(mode+' name')
            studio.name_entry.setText('Work');studio.confirm_name()
            self.assertTrue(studio.replace_row.isVisible(),mode);fits(mode+' replace')
            self.assertLess(bottom(studio.name_row),top(studio.replace_row),mode)
            # Nothing above the grid is pushed down (on a full screen the
            # open saved list shrinks instead).
            if studio.saved_list.isVisible(): self.assertLessEqual(top(studio.canvas),above,mode)
            else: self.assertEqual(top(studio.canvas),above,mode)
            studio.name_entry.setText('Other');self.assertFalse(studio.replace_row.isVisible(),mode);fits(mode+' renamed')
            studio._cancel_name();self.assertFalse(studio.name_row.isVisible(),mode);fits(mode+' cancelled')
            # Cancelled from the replace row: the window is fitted once, not
            # once per row.
            studio.save_template();studio.name_entry.setText('Work');studio.confirm_name()
            self.assertTrue(studio.replace_row.isVisible(),mode)
            fit,fitted=studio._fit_canvas,[]
            studio._fit_canvas=lambda *args,**kwargs:(fitted.append(1),fit(*args,**kwargs))[1]
            try: studio._cancel_name()
            finally: del studio._fit_canvas
            self.assertEqual(len(fitted),1,mode)
            self.assertFalse(studio.name_row.isVisible() or studio.replace_row.isVisible(),mode);fits(mode+' cancelled twice')
        naming('current')
        studio._activate_mode('new');self.settle();naming('new')
        studio.mode_combo.setCurrentIndex(studio.mode_combo.findData('edit'));self.settle()
        studio.edit_button.click();self.settle();naming('edit')
        studio.hide();studio.close()

    def test_custom_view_keeps_the_footer_on_a_small_screen(self):
        studio=Studio(self.controller);self.widgets.append(studio)
        studio.show();self.settle()
        studio._activate_mode('new');self.settle()
        studio.preset_combo.setCurrentIndex(studio.preset_combo.findData('custom'));self.settle()
        screen=studio.screen().availableGeometry()
        def fits(step):
            for _ in range(10): self.app.processEvents()
            self.assertLessEqual(studio._needed_height(),screen.height()-24,step)
            self.assertGreaterEqual(studio.canvas.minimumHeight(),120,step)
            bottom=studio.save_button.mapTo(studio,studio.save_button.rect().bottomLeft()).y()
            self.assertTrue(studio.save_button.isVisible());self.assertLess(bottom,studio.height(),step)
        fits('custom')
        studio.select_tile(0);self.settle();fits('tile selected')
        studio.split_selected('vertical');self.settle();studio.select_tile(0);self.settle();fits('split')
        studio.split_selected('horizontal');self.settle();studio.select_tile(0);self.settle()
        studio.merge_selected();self.settle();fits('merge')
