<?php
if (!defined('ABSPATH')) {
    exit;
}

add_action('rest_api_init', 'bbc_basketplan_register_routes');
function bbc_basketplan_register_routes() {
    register_rest_route('bbc/v1', '/matches', array(
        'methods'             => WP_REST_Server::CREATABLE,
        'callback'            => 'bbc_basketplan_upsert_matches',
        'permission_callback' => 'bbc_basketplan_rest_permission',
        'args'                => array(
            'matches' => array(
                'required' => true,
                'type'     => array('object', 'array'),
            ),
        ),
    ));
}

function bbc_basketplan_rest_permission() {
    return is_user_logged_in() && current_user_can('edit_posts');
}

function bbc_basketplan_validate_match($item) {
    if (!is_array($item)) {
        return new WP_Error('bbc_invalid_item', __('Objet match invalide.', 'bbc-coss-basketplan'));
    }
    if (empty($item['id']) || !is_string($item['id']) || trim($item['id']) === '') {
        return new WP_Error('bbc_missing_id', __('Champ "id" manquant ou vide.', 'bbc-coss-basketplan'));
    }
    if (empty($item['date']) || !is_string($item['date'])) {
        return new WP_Error('bbc_missing_date', __('Champ "date" manquant.', 'bbc-coss-basketplan'));
    }
    if (!preg_match('/^\d{4}-\d{2}-\d{2}$/', $item['date'])) {
        return new WP_Error('bbc_bad_date', __('Champ "date" mal formé (attendu : YYYY-MM-DD).', 'bbc-coss-basketplan'));
    }
    $parts = explode('-', $item['date']);
    if (!checkdate((int) $parts[1], (int) $parts[2], (int) $parts[0])) {
        return new WP_Error('bbc_bad_date', __('Champ "date" mal formé (date inexistante).', 'bbc-coss-basketplan'));
    }
    if (isset($item['time']) && $item['time'] !== '' && $item['time'] !== null
        && !preg_match('/^\d{2}:\d{2}$/', (string) $item['time'])) {
        return new WP_Error('bbc_bad_time', __('Champ "time" mal formé (attendu : HH:MM ou vide).', 'bbc-coss-basketplan'));
    }
    return true;
}

function bbc_basketplan_sanitize_match($item) {
    $string_fields = array('id', 'team', 'game_no', 'league', 'round', 'date', 'time', 'home', 'away', 'hall', 'result', 'status');
    $clean = array();
    foreach ($string_fields as $field) {
        $clean[$field] = isset($item[$field]) && $item[$field] !== null ? sanitize_text_field((string) $item[$field]) : '';
    }
    if (isset($item['is_home']) && $item['is_home'] !== null && $item['is_home'] !== '') {
        $clean['is_home'] = ((int) $item['is_home'] === 1) ? '1' : '0';
    } else {
        $clean['is_home'] = '';
    }
    return $clean;
}

function bbc_basketplan_find_match_post_id($match_id) {
    $query = new WP_Query(array(
        'post_type'      => 'match',
        'post_status'    => 'any',
        'posts_per_page' => 1,
        'fields'         => 'ids',
        'no_found_rows'  => true,
        'meta_query'     => array(array(
            'key'   => 'bbc_match_id',
            'value' => $match_id,
        )),
    ));
    return !empty($query->posts) ? (int) $query->posts[0] : 0;
}

function bbc_basketplan_upsert_one($item) {
    $clean = bbc_basketplan_sanitize_match($item);
    $post_id = bbc_basketplan_find_match_post_id($clean['id']);

    if ($post_id === 0) {
        $title = $clean['date'] . ' ' . $clean['home'] . ' - ' . $clean['away'];
        $post_id = wp_insert_post(array(
            'post_type'   => 'match',
            'post_status' => 'publish',
            'post_title'  => $title,
        ), true);
        if (is_wp_error($post_id)) {
            return array('id' => $clean['id'], 'action' => 'error', 'message' => $post_id->get_error_message());
        }
        $action = 'created';
    } else {
        $changed = false;
        foreach (bbc_basketplan_meta_fields() as $field) {
            if (get_post_meta($post_id, 'bbc_' . $field, true) !== $clean[$field]) {
                $changed = true;
                break;
            }
        }
        $action = $changed ? 'updated' : 'unchanged';
    }

    foreach (bbc_basketplan_meta_fields() as $field) {
        update_post_meta($post_id, 'bbc_' . $field, $clean[$field]);
    }

    if ($clean['team'] !== '') {
        $term = get_term_by('name', $clean['team'], 'bbc_equipe');
        if (!$term) {
            $inserted = wp_insert_term($clean['team'], 'bbc_equipe');
            if (!is_wp_error($inserted)) {
                $term = get_term($inserted['term_id'], 'bbc_equipe');
            }
        }
        if ($term && !is_wp_error($term)) {
            wp_set_object_terms($post_id, array((int) $term->term_id), 'bbc_equipe', false);
        }
    }

    return array('id' => $clean['id'], 'action' => $action);
}

function bbc_basketplan_upsert_matches(WP_REST_Request $request) {
    $payload = $request->get_json_params();
    if (!is_array($payload) || empty($payload)) {
        return new WP_Error('bbc_empty_payload', __('Charge utile vide ou invalide.', 'bbc-coss-basketplan'), array('status' => 400));
    }

    $is_single = isset($payload['id']);
    $items = $is_single ? array($payload) : array_values($payload);

    foreach ($items as $index => $item) {
        $valid = bbc_basketplan_validate_match($item);
        if (is_wp_error($valid)) {
            $label = $is_single ? '' : '[' . $index . '] ';
            return new WP_Error(
                $valid->get_error_code(),
                $label . $valid->get_error_message(),
                array('status' => 400)
            );
        }
    }

    $results = array();
    $created = 0;
    $updated = 0;
    $errors = array();
    foreach ($items as $item) {
        $result = bbc_basketplan_upsert_one($item);
        if ($result['action'] === 'created') {
            $created++;
        } elseif ($result['action'] === 'updated') {
            $updated++;
        }
        if ($result['action'] === 'error') {
            $errors[] = $result;
        }
        $results[] = $result;
    }

    if ($is_single) {
        $first = $results[0];
        $status = ($first['action'] === 'created') ? 201 : 200;
        return new WP_REST_Response($first, $status);
    }

    return new WP_REST_Response(array(
        'results' => $results,
        'created' => $created,
        'updated' => $updated,
        'errors'  => $errors,
    ), 200);
}
