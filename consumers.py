import asyncio
import json
import uuid

from channels.generic.websocket import AsyncWebsocketConsumer
from channels.db import database_sync_to_async
from django.db import connection
from django.utils import timezone

from .models import Room, RoomMember, RoomMessage

EMPTY_ROOM_GRACE_SECONDS = 30
# the owner (room creator) may refresh or drop briefly; after this the room ends for everyone
OWNER_GRACE_SECONDS = 15
OPEN_STATUSES = ('active', 'live')

# online flags left over from a previous server run (nobody is connected to a fresh process)
_presence_reset = False

# (room_id, user_id) -> channel of that user's newest connection. A dropped connection the
# server only notices after the browser already reconnected must not mark the user as gone.
_latest_connection = {}


def live_room_group(room_id):
    """Every watch-page viewer of a room."""
    return 'live_room_%s' % room_id


def live_viewer_group(room_id, viewer_id):
    return 'live_room_%s_viewer_%s' % (room_id, viewer_id)


def is_superuser(user_id):
    """Same rules as user_details(): Odoo admin (id 1, Settings) or a Recruitment Admin."""
    with connection.cursor() as cr:
        cr.execute("""
            SELECT 1 FROM res_users A
            JOIN res_groups_users_rel D ON A.id = D.uid
            JOIN res_groups E ON E.id = D.gid
            JOIN ir_module_category H ON H.id = E.category_id
            WHERE A.id = %s AND (
                (H.name = 'Administration' AND E.name = 'Settings' AND A.id = 1)
                OR (H.name = 'Recruitment' AND E.name = 'Admin' AND EXISTS (
                    SELECT 1 FROM recruitment_admin RA WHERE RA.partner_id = A.partner_id))
            ) LIMIT 1""", (user_id,))
        return cr.fetchone() is not None


class RoomAudioConsumer(AsyncWebsocketConsumer):
    """
    Clubhouse-style audio room signaling (WebRTC mesh).

    ws/room/<room_id>/<user_id>/

    Client -> server:
      {"type": "offer"|"answer"|"ice", "to": <user_id>, "data": {...}}   relayed to one peer
      {"type": "mute", "muted": true|false}
      {"type": "raise_hand", "raised": true|false}
      {"type": "camera", "on": true|false}                       camera state, relayed to everyone
      {"type": "chat", "text": "...", "to": <user_id>}           to omitted = everyone
      any member (one broadcaster at a time; stop: the broadcaster or a host):
      {"type": "go_live"} / {"type": "stop_live"}                broadcast to the watch page
      {"type": "live_signal", "to_viewer": <id>, "data": {...}}  WebRTC to one viewer
      host only:
      {"type": "set_role", "user_id": <id>, "role": "speaker"|"listener"|"host"}
      {"type": "remove", "user_id": <id>}
      {"type": "end_room"}

    Server -> client:
      participants, peer_joined, peer_left, offer/answer/ice (with "from"),
      chat_history, chat, member_updated, removed, room_ended, error,
      live_status, viewer_joined, viewer_left, live_signal (with "from_viewer")
    """

    async def connect(self):
        self.room_id = int(self.scope['url_route']['kwargs']['room_id'])
        self.user_id = int(self.scope['url_route']['kwargs']['user_id'])
        self.room_group = 'audio_room_%s' % self.room_id
        self.user_group = 'audio_room_%s_user_%s' % (self.room_id, self.user_id)

        # Open room: anyone can join; first-time users are added as speakers (host can demote)
        joined = await self.join_member()
        if not joined:
            # accept first: a close before accept reaches the browser as a plain 1006,
            # and it would keep retrying instead of showing "room closed"
            await self.accept()
            await self.close(code=4003)
            return
        _latest_connection[(self.room_id, self.user_id)] = self.channel_name

        await self.channel_layer.group_add(self.room_group, self.channel_name)
        await self.channel_layer.group_add(self.user_group, self.channel_name)
        await self.accept()
        self.joined = True

        await self.set_online(True)
        await self.send_json({'type': 'participants', 'participants': await self.get_participants()})
        await self.send_json({'type': 'chat_history', 'messages': await self.get_chat_history()})
        await self.send_json(await self.get_live_status())
        await self.broadcast({'type': 'peer_joined', 'member': await self.get_member()})

    async def disconnect(self, close_code):
        if not getattr(self, 'joined', False):
            return
        key = (self.room_id, self.user_id)
        if _latest_connection.get(key) != self.channel_name:
            # this user already reconnected (or opened another tab): they're still here
            await self.channel_layer.group_discard(self.room_group, self.channel_name)
            await self.channel_layer.group_discard(self.user_group, self.channel_name)
            return
        _latest_connection.pop(key, None)
        await self.set_online(False)
        await self.broadcast({'type': 'peer_left', 'user_id': self.user_id})
        if (await self.get_live_status())['live_by'] == self.user_id:
            await self.stop_live()
        await self.channel_layer.group_discard(self.room_group, self.channel_name)
        await self.channel_layer.group_discard(self.user_group, self.channel_name)
        asyncio.create_task(self.close_room_if_empty(self.room_id))
        if self.user_id == await self.get_owner_id():
            asyncio.create_task(self.close_room_if_owner_gone(self.room_id, self.user_id))

    @staticmethod
    async def close_room_if_owner_gone(room_id, owner_id):
        """The owner left: unless they're back within the grace period, end the room for all."""
        await asyncio.sleep(OWNER_GRACE_SECONDS)
        closed = await database_sync_to_async(
            lambda: 0 if RoomMember.objects.filter(
                room_id=room_id, user_id=owner_id, is_online=True).exists()
            else Room.objects.filter(id=room_id, status__in=OPEN_STATUSES)
            .update(status='closed', live_by=None, live_started_at=None)
        )()
        if closed:
            from channels.layers import get_channel_layer
            layer = get_channel_layer()
            await layer.group_send('audio_room_%s' % room_id,
                                   {'type': 'room.event', 'payload': {'type': 'room_ended'}})
            await layer.group_send(live_room_group(room_id),
                                   {'type': 'room.event', 'payload': {'type': 'live_ended'}})

    @staticmethod
    async def close_room_if_empty(room_id):
        """Close the room once nobody is left; the grace period lets a page refresh rejoin."""
        await asyncio.sleep(EMPTY_ROOM_GRACE_SECONDS)
        closed = await database_sync_to_async(
            lambda: Room.objects.filter(id=room_id, status__in=['active', 'live'])
            .exclude(members__is_online=True).update(status='closed', live_by=None)
        )()
        if closed:
            from channels.layers import get_channel_layer
            await get_channel_layer().group_send(
                live_room_group(room_id), {'type': 'room.event', 'payload': {'type': 'live_ended'}})

    async def receive(self, text_data=None, bytes_data=None):
        try:
            data = json.loads(text_data or '{}')
        except ValueError:
            return
        msg_type = data.get('type')

        if msg_type in ('offer', 'answer', 'ice'):
            target = data.get('to')
            if target:
                await self.send_to_user(target, {
                    'type': msg_type, 'from': self.user_id, 'data': data.get('data')})

        elif msg_type == 'mute':
            member = await self.get_member()
            muted = bool(data.get('muted', True))
            if not muted and member['role'] == 'listener':
                await self.send_json({'type': 'error', 'message': 'Listeners cannot unmute'})
                return
            await self.update_member(self.user_id, is_muted=muted)
            await self.broadcast({'type': 'member_updated', 'member': await self.get_member()})

        elif msg_type == 'camera':
            await self.broadcast({'type': 'camera', 'user_id': self.user_id, 'on': bool(data.get('on'))})

        elif msg_type == 'chat':
            # "to" omitted = everyone; "to": <user_id> = private to that member
            text = (data.get('text') or '').strip()[:2000]
            if not text:
                return
            recipient = data.get('to')
            chat = await self.save_chat(text, int(recipient) if recipient else None)
            if chat is None:
                await self.send_json({'type': 'error', 'message': 'That person is not in this room'})
            elif chat['recipient_id']:
                await self.send_to_user(chat['recipient_id'], {'type': 'chat', 'message': chat})
                await self.send_json({'type': 'chat', 'message': chat})
            else:
                await self.broadcast({'type': 'chat', 'message': chat})

        elif msg_type in ('go_live', 'stop_live'):
            # for now any member may broadcast (one at a time); is_superuser() is kept
            # in case it should be limited again
            status = await self.get_live_status()
            if msg_type == 'go_live':
                if status['live'] and status['live_by'] != self.user_id:
                    return  # someone else is already broadcasting this room
                await self.set_live(self.user_id)
                await self.broadcast(await self.get_live_status())
            else:
                me = await self.get_member()
                if status['live_by'] == self.user_id or (me and me['role'] == 'host'):
                    await self.stop_live()

        elif msg_type == 'live_signal':
            # only the current broadcaster talks WebRTC with viewers
            viewer_id = str(data.get('to_viewer') or '')
            if viewer_id and (await self.get_live_status())['live_by'] == self.user_id:
                await self.channel_layer.group_send(
                    live_viewer_group(self.room_id, viewer_id),
                    {'type': 'room.event', 'payload': {'type': 'live_signal', 'data': data.get('data')}})

        elif msg_type == 'raise_hand':
            await self.update_member(self.user_id, hand_raised=bool(data.get('raised', True)))
            await self.broadcast({'type': 'member_updated', 'member': await self.get_member()})

        elif msg_type in ('set_role', 'remove', 'end_room'):
            me = await self.get_member()
            if not me or me['role'] != 'host':
                await self.send_json({'type': 'error', 'message': 'Only host can do this'})
                return

            if msg_type == 'set_role':
                target, role = data.get('user_id'), data.get('role')
                if role not in ('host', 'speaker', 'listener'):
                    return
                fields = {'role': role, 'hand_raised': False}
                if role == 'listener':
                    fields['is_muted'] = True
                await self.update_member(target, **fields)
                await self.broadcast({'type': 'member_updated', 'member': await self.get_member(target)})

            elif msg_type == 'remove':
                target = data.get('user_id')
                await self.update_member(target, role='blocked', is_online=False,
                                         is_muted=True, hand_raised=False)
                await self.channel_layer.group_send(
                    'audio_room_%s_user_%s' % (self.room_id, target), {'type': 'room.kick'})
                await self.broadcast({'type': 'peer_left', 'user_id': target})

            elif msg_type == 'end_room':
                await self.set_room_status('closed')
                await self.broadcast({'type': 'room_ended'})

    # ---------------- group handlers ----------------

    async def room_event(self, event):
        await self.send_json(event['payload'])

    async def room_kick(self, event):
        await self.send_json({'type': 'removed'})
        await self.close()

    # ---------------- helpers ----------------

    async def send_json(self, payload):
        await self.send(text_data=json.dumps(payload, default=str))

    async def broadcast(self, payload):
        await self.channel_layer.group_send(self.room_group, {'type': 'room.event', 'payload': payload})

    async def send_to_user(self, user_id, payload):
        await self.channel_layer.group_send(
            'audio_room_%s_user_%s' % (self.room_id, user_id), {'type': 'room.event', 'payload': payload})

    async def stop_live(self):
        await self.set_live(None)
        await self.broadcast(await self.get_live_status())
        await self.channel_layer.group_send(
            live_room_group(self.room_id), {'type': 'room.event', 'payload': {'type': 'live_ended'}})

    @database_sync_to_async
    def set_live(self, user_id):
        Room.objects.filter(id=self.room_id).update(
            live_by=user_id, live_started_at=timezone.now() if user_id else None)

    @database_sync_to_async
    def get_live_status(self):
        room = Room.objects.filter(id=self.room_id).values('live_by', 'live_started_at').first() or {}
        return {
            'type': 'live_status',
            'live': room.get('live_by') is not None,
            'live_by': room.get('live_by'),
            'started_at': room['live_started_at'].isoformat() if room.get('live_started_at') else None,
        }

    @database_sync_to_async
    def save_chat(self, text, recipient_id=None):
        """Store a chat message; None if the private recipient isn't a member of the room."""
        if recipient_id and not RoomMember.objects.filter(
                room_id=self.room_id, user_id=recipient_id).exclude(role='blocked').exists():
            return None
        sender = RoomMember.objects.filter(room_id=self.room_id, user_id=self.user_id).first()
        chat = RoomMessage.objects.create(
            room_id=self.room_id, sender_id=self.user_id,
            sender_name=sender.name if sender else '', recipient_id=recipient_id, text=text)
        return self._chat_dict(chat)

    @database_sync_to_async
    def get_chat_history(self):
        """Last 100 messages this user may see: everyone's plus their own private ones."""
        from django.db.models import Q
        chats = RoomMessage.objects.filter(room_id=self.room_id).filter(
            Q(recipient_id__isnull=True) | Q(sender_id=self.user_id) | Q(recipient_id=self.user_id),
        ).order_by('-id')[:100]
        return [self._chat_dict(c) for c in reversed(chats)]

    @staticmethod
    def _chat_dict(chat):
        return {
            'id': chat.id,
            'sender_id': chat.sender_id,
            'sender_name': chat.sender_name,
            'recipient_id': chat.recipient_id,
            'text': chat.text,
            'created_at': chat.created_at.isoformat(),
        }

    @database_sync_to_async
    def get_member(self, user_id=None):
        return RoomMember.objects.filter(
            room_id=self.room_id, user_id=user_id or self.user_id, room__status__in=['active', 'live']
        ).values('user_id', 'name', 'phone', 'role', 'is_online', 'is_muted', 'hand_raised').first()

    @database_sync_to_async
    def get_participants(self):
        return list(RoomMember.objects.filter(room_id=self.room_id, is_online=True).values(
            'user_id', 'name', 'phone', 'role', 'is_muted', 'hand_raised'))

    @database_sync_to_async
    def set_online(self, online):
        fields = {'is_online': online}
        if not online:
            fields.update(is_muted=True, hand_raised=False)
        RoomMember.objects.filter(room_id=self.room_id, user_id=self.user_id).update(**fields)
        if online:
            Room.objects.filter(id=self.room_id, status='active').update(status='live')

    @database_sync_to_async
    def update_member(self, user_id, **fields):
        RoomMember.objects.filter(room_id=self.room_id, user_id=user_id).update(**fields)

    @database_sync_to_async
    def join_member(self):
        """
        Add the user as a speaker if new; refuse blocked or unknown users.
        Only the owner can open the room: others are refused while the owner is away,
        and the owner opening the link of a closed room reopens it.
        """
        global _presence_reset
        from .views import check_room_tables_exist
        check_room_tables_exist()
        if not _presence_reset:
            _presence_reset = True
            RoomMember.objects.filter(is_online=True).update(is_online=False)

        room = Room.objects.filter(id=self.room_id).values('status', 'created_by').first()
        if not room:
            return False
        owner_id = room['created_by']
        if self.user_id == owner_id:
            if room['status'] not in OPEN_STATUSES:
                Room.objects.filter(id=self.room_id).update(
                    status='active', live_by=None, live_started_at=None)
        elif room['status'] not in OPEN_STATUSES:
            return False
        elif owner_id and not RoomMember.objects.filter(
                room_id=self.room_id, user_id=owner_id, is_online=True).exists():
            return False
        member = RoomMember.objects.filter(room_id=self.room_id, user_id=self.user_id).first()
        if member:
            return member.role != 'blocked'
        with connection.cursor() as cr:
            cr.execute("""SELECT P.name, P.phone FROM res_users U
                JOIN res_partner P ON P.id = U.partner_id WHERE U.id = %s""", (self.user_id,))
            row = cr.fetchone()
        if not row:
            return False
        RoomMember.objects.create(room_id=self.room_id, user_id=self.user_id,
                                  name=row[0] or '', phone=row[1] or '', role='speaker')
        return True

    @database_sync_to_async
    def get_owner_id(self):
        return Room.objects.filter(id=self.room_id).values_list('created_by', flat=True).first()

    @database_sync_to_async
    def set_room_status(self, status):
        Room.objects.filter(id=self.room_id).update(status=status)


class LiveViewerConsumer(AsyncWebsocketConsumer):
    """
    Public watch page for a room a Superuser is broadcasting.

    ws/live/<room_id>/   that room
    ws/live/             whichever room went live most recently

    Client -> server:  {"type": "answer"|"ice", "data": {...}}   relayed to the broadcaster
    Server -> client:  welcome, live_signal (offer/ice from the broadcaster), live_ended
    """

    async def connect(self):
        room_id = self.scope['url_route']['kwargs'].get('room_id')
        self.room_id = int(room_id) if room_id else None
        self.viewer_id = uuid.uuid4().hex[:12]
        self.room = await self.get_live_room()
        if not self.room:
            await self.close(code=4004)  # not broadcasting right now
            return
        self.room_id = self.room['id']

        await self.channel_layer.group_add(live_room_group(self.room_id), self.channel_name)
        await self.channel_layer.group_add(
            live_viewer_group(self.room_id, self.viewer_id), self.channel_name)
        await self.accept()
        self.joined = True

        await self.send(text_data=json.dumps({
            'type': 'welcome',
            'viewer_id': self.viewer_id,
            'room_id': self.room_id,
            'room_name': self.room['name'],
            'description': self.room['description'],
            'started_at': self.room['live_started_at'].isoformat() if self.room['live_started_at'] else None,
        }))
        await self.to_broadcaster({'type': 'viewer_joined', 'viewer_id': self.viewer_id})

    async def disconnect(self, close_code):
        if not getattr(self, 'joined', False):
            return
        await self.to_broadcaster({'type': 'viewer_left', 'viewer_id': self.viewer_id})
        await self.channel_layer.group_discard(live_room_group(self.room_id), self.channel_name)
        await self.channel_layer.group_discard(
            live_viewer_group(self.room_id, self.viewer_id), self.channel_name)

    async def receive(self, text_data=None, bytes_data=None):
        try:
            data = json.loads(text_data or '{}')
        except ValueError:
            return
        if data.get('type') in ('answer', 'ice'):
            await self.to_broadcaster({
                'type': 'live_signal', 'from_viewer': self.viewer_id,
                'data': {'kind': data['type'], 'data': data.get('data')}})

    async def room_event(self, event):
        await self.send(text_data=json.dumps(event['payload'], default=str))
        if event['payload'].get('type') == 'live_ended':
            await self.close()

    async def to_broadcaster(self, payload):
        room = await self.get_live_room()
        if room:
            await self.channel_layer.group_send(
                'audio_room_%s_user_%s' % (self.room_id, room['live_by']),
                {'type': 'room.event', 'payload': payload})

    @database_sync_to_async
    def get_live_room(self):
        from .views import check_room_tables_exist
        check_room_tables_exist()
        rooms = Room.objects.filter(status__in=['active', 'live'], live_by__isnull=False)
        if self.room_id:
            rooms = rooms.filter(id=self.room_id)
        return rooms.order_by('-live_started_at').values(
            'id', 'name', 'description', 'live_by', 'live_started_at').first()
