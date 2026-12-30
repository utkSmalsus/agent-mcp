<?php
declare(strict_types=1);

/** Who may write a report onto a meeting: its organizer, or one of the named administrators. No network here. */
final class MeetingAccess
{
    /** Deepak, Stefan and the Meeting Tool owner (each with every account they use); `teams.meetingAdmins` in the config replaces this list. */
    public const DEFAULT_ADMINS = [
        'deepak@hochhuth-consulting.de',
        'stefan@hochhuth-consulting.de',
        'stefan.hochhuth@hochhuth-consulting.de',
        'utkarsh.srivastava@hochhuth-consulting.de',
        'hhhh-dev04@hochhuth-consulting.de',
    ];

    /**
     * The organizer's SharePoint user id, resolved like the Meeting Tool does (sharePointDataService mapMeeting):
     * ProjectJSON._mmtOrganizerId first, then the "Organizer" entry of ParticipantRoles. Null when neither is set;
     * only then is the creator the organizer (migrated meetings were created by the migration account).
     */
    public static function organizerId(array $fields): ?string
    {
        $project = $fields['ProjectJSON'] ?? null;
        $project = is_string($project) ? json_decode($project, true) : $project;
        $fromMeta = is_array($project) ? trim((string) ($project['_mmtOrganizerId'] ?? '')) : '';
        if ($fromMeta !== '') {
            return $fromMeta;
        }
        $roles = $fields['ParticipantRoles'] ?? null;
        $roles = is_string($roles) ? json_decode($roles, true) : $roles;
        foreach (is_array($roles) ? $roles : [] as $id => $role) {
            if (is_string($role) && strtolower($role) === 'organizer' && ctype_digit((string) $id)) {
                return (string) $id;
            }
        }
        return null;
    }

    /**
     * @param array<string,string> $emailByUserId SharePoint user id => email (from the Task Users list)
     * @return array{organizerId: ?string, organizerEmail: string}
     */
    public static function info(array $fields, ?string $creatorEmail, array $emailByUserId): array
    {
        $id = self::organizerId($fields);
        $email = $id !== null ? ($emailByUserId[$id] ?? '') : (string) $creatorEmail;
        return ['organizerId' => $id, 'organizerEmail' => mb_strtolower(trim($email))];
    }

    /**
     * Only verified emails count, never display names (two people can share a name).
     * @param ?array $caller the signed-in person (email, name); null for the shared token, which has no identity
     */
    public static function canWrite(?array $caller, array $info, array $admins): bool
    {
        $email = mb_strtolower(trim((string) ($caller['email'] ?? '')));
        if ($email === '') {
            return false;
        }
        if (in_array($email, array_map('mb_strtolower', $admins), true)) {
            return true;
        }
        return $info['organizerEmail'] !== '' && $info['organizerEmail'] === $email;
    }

    public static function denyMessage(): string
    {
        return 'Only the organizer of this meeting, or Deepak, Stefan and the Meeting Tool owner, can save a report onto it. '
            . 'Nothing was saved. Ask the organizer to save it, or to run the analysis in the Meeting Tool.';
    }
}
