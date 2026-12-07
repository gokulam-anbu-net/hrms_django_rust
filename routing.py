from django.urls import re_path

from .consumers import LiveViewerConsumer, RoomAudioConsumer


websocket_urlpatterns = [

    re_path(
        r'ws/room/(?P<room_id>\d+)/(?P<user_id>\d+)/$',
        RoomAudioConsumer.as_asgi()
    ),

    re_path(
        r'ws/live/(?P<room_id>\d+)/$',
        LiveViewerConsumer.as_asgi()
    ),

    # whichever room is live right now (floating player on every page)
    re_path(
        r'ws/live/$',
        LiveViewerConsumer.as_asgi()
    ),

]
