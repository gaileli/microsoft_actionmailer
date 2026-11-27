module MicrosoftActionmailer
  module Api
    # Creates a message and saves in 'Draft' mailFolder
    def ms_create_message(token, subject, content, to_addresses, cc_addresses, bcc_addresses, reply_to, attachments, api_user_dir)

      attachment_list = []
      attachments.each do |attachment|
        data = { "@odata.type": "#microsoft.graph.fileAttachment",
                 "name": attachment.filename,
                 "contentType": attachment.content_type,
                 "contentBytes": Base64.encode64(attachment.body.raw_source)
               }
        # Inline attachments (attachments.inline[...]) are referenced from the HTML body as
        # src="cid:<cid>"; Graph needs the matching contentId and isInline to embed them.
        if attachment.inline?
          data[:isInline] = true
          data[:contentId] = attachment.cid
        end
        attachment_list << data
      end

      to_recipients = []
      to_addresses.each do |address|
        data = { "emailAddress": { "address": address } }
        to_recipients << data
      end

      cc_recipients = []
      cc_addresses.each do |address|
        data = { "emailAddress": { "address": address } }
        cc_recipients << data
      end if cc_addresses.present?

      bcc_recipients = []
      bcc_addresses.each do |address|
        data = { "emailAddress": { "address": address } }
        bcc_recipients << data
      end if bcc_addresses.present?

      reply_to_recipients = []
      reply_to.each do |address|
        data = { "emailAddress": { "address": address } }
        reply_to_recipients << data
      end if reply_to.present?
      
      query = {
        "subject": subject,
        "importance": "Normal",
        "body":{
          "contentType": "HTML",
          "content": content
        },
        "toRecipients": to_recipients,
        "ccRecipients": cc_recipients,
        "bccRecipients": bcc_recipients,
        "replyTo": reply_to_recipients,
        "attachments": attachment_list
      }

      create_message_url = "/v1.0/#{api_user_dir}/messages"
      req_method = 'post'
      response = make_api_call create_message_url, token, query,req_method
      raise response.parsed_response.to_s || "Request returned #{response.code}" unless response.code == 201
      response
    end

    # Sends the message created using message id
    def ms_send_message(token, message_id, api_user_dir)
      send_message_url = "/v1.0/#{api_user_dir}/messages/#{message_id}/send"
      req_method = 'post'
      query = {}
      response = make_api_call send_message_url, token, query,req_method
      raise response.parsed_response.to_s || "Request returned #{response.code}" unless response.code == 202
      response
    end

    def make_api_call(endpoint, token, params = nil, req_method)
      headers = {
        'Authorization'=> "Bearer #{token}",
        'Content-Type' => 'application/json'
      }

      query = params || {}
      if req_method == 'get'
        HTTParty.get "#{GRAPH_HOST}#{endpoint}",
                   headers: headers,
                   query: query
      elsif req_method == 'post'
        HTTParty.post "#{GRAPH_HOST}#{endpoint}",
                   headers: headers,
                   body: query.to_json
      end
    end
  end
end
