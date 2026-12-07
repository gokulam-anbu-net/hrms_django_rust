from django.db import models

# Create your models here.
from django.db import models


class LiveSession(models.Model):
    user_id = models.IntegerField()
    applicant_id = models.IntegerField(null=True,blank=True)
    status = models.CharField(max_length=20, default="live")
    created_at = models.DateTimeField(auto_now_add=True)


class LiveSessionJobs(models.Model):
    livesession = models.ForeignKey(
        LiveSession,
        on_delete=models.CASCADE,
        related_name='jobs'
    )

    job_id = models.IntegerField()  # or ForeignKey to Job model

    room_name = models.CharField(max_length=255)

    meet_status = models.CharField(
        max_length=20,
        null=True,
        blank=True
    )
    scheduled_at = models.DateTimeField(
        null=True,
        blank=True
    )

    alert_sent = models.BooleanField(default=False)
    created_at = models.DateTimeField(auto_now_add=True)
    
    email_status = models.CharField(max_length=20,null=True,blank=True)
    email_sent_at = models.DateTimeField(null=True,blank=True)
    email_error = models.CharField(max_length=500,null=True,blank=True)

    interview_type = models.CharField(
        max_length=25,
        null=True,
        blank=True, default="manual"
    )


class Room(models.Model):
    name = models.CharField(max_length=255)
    description = models.TextField(null=True, blank=True)
    created_by = models.IntegerField(null=True, blank=True)  # admin res_users id
    status = models.CharField(max_length=20, default="active")  # active / live / closed
    created_at = models.DateTimeField(auto_now_add=True)
    live_by = models.IntegerField(null=True, blank=True)  # Superuser broadcasting to the watch page
    live_started_at = models.DateTimeField(null=True, blank=True)


class RoomMember(models.Model):
    room = models.ForeignKey(
        Room,
        on_delete=models.CASCADE,
        related_name='members'
    )
    user_id = models.IntegerField()  # res_users id
    name = models.CharField(max_length=255)
    phone = models.CharField(max_length=20)
    role = models.CharField(max_length=20, default="speaker")  # host / speaker / listener / blocked
    is_online = models.BooleanField(default=False)
    is_muted = models.BooleanField(default=True)
    hand_raised = models.BooleanField(default=False)
    joined_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        unique_together = ('room', 'user_id')


class RoomMessage(models.Model):
    room = models.ForeignKey(
        Room,
        on_delete=models.CASCADE,
        related_name='messages'
    )
    sender_id = models.IntegerField()  # res_users id
    sender_name = models.CharField(max_length=255)
    recipient_id = models.IntegerField(null=True, blank=True)  # null = everyone, else private
    text = models.TextField()
    created_at = models.DateTimeField(auto_now_add=True)
