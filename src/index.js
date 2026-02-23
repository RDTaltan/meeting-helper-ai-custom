// <copyright file="index.js" company="Microsoft">
// Copyright (c) Microsoft. All rights reserved.
// </copyright>


// Import required packages
const restify = require("restify");

// This bot's adapter
const adapter = require("./adapter"); 

// serever.js
 const serverAPI = require("./serverAPI");

 // tableStorageService.js
  const tableStorageService = require("./tableStorageService");

 const { DecryptionHelper } = require("./helper/decryption-helper");

 const { ConnectorClient, MicrosoftAppCredentials } = require('botframework-connector'); 
 
const config = require("./config");

const credentials = new MicrosoftAppCredentials(process.env.BOT_ID,process.env.BOT_PASSWORD);

const { Application, ActionPlanner, OpenAIModel, PromptManager } = require("@microsoft/teams-ai");

const { v4: uuidv4 } = require('uuid');

const path = require("path"); 

const { userInfo } = require("os");

const appInsights = require('applicationinsights');

// Configure Application Insights with your instrumentation key or connection string
const instrumentationKey = config.APPINSIGHTS_INSTRUMENTATIONKEY;

// Or use connection string
const connectionString = config.APPINSIGHTS_CONNECTIONSTRING;

appInsights.setup(connectionString || instrumentationKey)
    .setAutoCollectRequests(true)
    .setAutoCollectPerformance(true, true)
    .setAutoCollectExceptions(true)
    .setAutoCollectDependencies(true)
    .setAutoCollectConsole(true, true)
    .setUseDiskRetryCaching(true)
    .start();
    
const client = appInsights.defaultClient;
 
// Create HTTP server.
const server = restify.createServer();
server.use(restify.plugins.bodyParser());
server.use(restify.plugins.queryParser());

// DEBUG: Log ALL incoming requests to catch any Graph notifications
server.pre(function(req, res, next) {
  const ts = new Date().toISOString();
  console.log(`[${ts}] >>> INCOMING: ${req.method} ${req.url} from ${req.headers['x-forwarded-for'] || req.connection.remoteAddress}`);
  if (req.url.includes('EventHandler')) {
    console.log(`[${ts}] >>> EventHandler Headers:`, JSON.stringify(req.headers).substring(0, 500));
  }
  return next();
});

server.listen(process.env.port || process.env.PORT || 3978, () => {
  console.log(`\nBot Started, ${server.name} listening to ${server.url}`);
  console.log(`DEBUG MODE: All incoming requests will be logged`);
});
 
// Store conversation references
const conversationReferences = {};

// Simulated in-memory storage for request IDs
const processedRequests = new Set();

function alreadyProcessed(requestId) {
  return processedRequests.has(requestId);
}

function markAsProcessed(requestId) {
  processedRequests.add(requestId);
} 

// This function is designed for a webhook that triggers when a meeting begins or ends within a particular subscription.
server.post("/EventHandler", async (req, res) => {
  console.log(">>> EventHandler hit! URL:", req.url, "Method:", req.method);
  client.trackEvent({ name: "EventHandler_Hit", properties: { url: req.url, method: req.method } });

  // Handle Graph API subscription validation request
  // Graph sends POST /EventHandler?validationToken=<token> during subscription creation
  if (req.query && req.query.validationToken) {
    console.log(">>> Validation token received, echoing back");
    client.trackEvent({ name: "EventHandler_Validation", properties: { hasToken: "true" } });
    res.writeHead(200, { 'Content-Type': 'text/plain' });
    res.end(req.query.validationToken);
    return;
  }

  // Handle actual change notifications
  try {
    if (!req.body || !req.body.value || !req.body.value.length) {
      console.log(">>> EventHandler: No notification body/value received. Body keys:", req.body ? Object.keys(req.body) : "null");
      console.log(">>> EventHandler: Raw body sample:", JSON.stringify(req.body).substring(0, 300));
      res.send(200);
      return;
    }

    var notification = req.body.value;
    console.log(">>> EventHandler: FULL notification[0] keys:", Object.keys(notification[0]).join(", "));
    console.log(">>> EventHandler: clientState:", notification[0].clientState);
    console.log(">>> EventHandler: hasEncryptedContent:", !!notification[0].encryptedContent);
    console.log(">>> EventHandler: Notification received, count:", notification.length);
    console.log(">>> EventHandler: subscriptionId:", notification[0].subscriptionId);
    console.log(">>> EventHandler: changeType:", notification[0].changeType);
    console.log(">>> EventHandler: resource:", notification[0].resource);
    client.trackEvent({ name: "EventHandler_Notification", properties: { 
      subscriptionId: notification[0].subscriptionId || "N/A",
      changeType: notification[0].changeType || "N/A",
      resource: notification[0].resource || "N/A"
    }});

    var responsePayload = null;
    try {
      responsePayload = await DecryptionHelper.processEncryptedNotification(notification);
    } catch (decryptErr) {
      console.error(">>> EventHandler: Decryption failed:", decryptErr.message);
      client.trackException({ exception: decryptErr, properties: { EventHandler: "DecryptionFailed" } });
      res.send(200); // Always return 200 to Graph to prevent retries
      return;
    }

    if (!responsePayload) {
      console.log(">>> EventHandler: Decryption returned null (signature invalid?)");
      client.trackEvent({ name: "EventHandler_DecryptionNull", properties: { note: "Signature validation failed or empty payload" } });
      res.send(200);
      return;
    }

    console.log(">>> EventHandler: eventType =", responsePayload.eventType);
    client.trackEvent({ name: "EventHandler_EventType", properties: { eventType: responsePayload.eventType } });
            
    if(responsePayload.eventType === "Microsoft.Communication.CallEnded")
    { 
      client.trackEvent({ name: "CallEnded_Processing", properties: { EventHandler: responsePayload.eventType } });
            
      var requestId = req.rawHeaders[3] + req.body.value[0].resource; 

      if (alreadyProcessed(requestId)) {
        console.log(`Request ${requestId} already processed`);
        res.send(200);
        return;
      }

      // Mark as processed immediately to prevent duplicate processing
      markAsProcessed(requestId);

      // Respond to Graph API immediately (Graph expects quick response)
      // Then process transcript retrieval asynchronously in background
      res.send(200);
      console.log(">>> CallEnded: Acknowledged Graph notification, starting async processing...");

      // Capture request data before async processing (req may be gone)
      const resource = req.body.value[0].resource;
      const userId = req.body.value[0].clientState.split('|')[0];
      const tenantId = req.body.value[0].clientState.split('|')[1];
      const subscriptionId = req.body.value[0].subscriptionId;

      // Process in background (fire-and-forget)
      (async () => {
        try {
          client.trackEvent({ name: "CallEnded_GetTranscription", properties: { EventHandler: "getMeetingTranscription" } });
                
          // First, get the online meeting details to obtain the actual meeting ID
          var onlineMeetingDetail = await serverAPI.getMeetingDetailsUsingSubscription(
            resource, userId, tenantId
          );

          console.log(">>> CallEnded: Got meeting ID:", onlineMeetingDetail.id, "Subject:", onlineMeetingDetail.subject);

          // Use the actual meeting ID from onlineMeetingDetail, NOT encryptionCertificateId
          var meetingDetails = await serverAPI.getMeetingTranscription(
            resource, userId, tenantId, onlineMeetingDetail.id
          );

          // Process the webhook payload
          console.log('Processing webhook payload for CallEnded');
          client.trackEvent({ name: "CallEnded_MeetingDetails", properties: { meetingDetails: typeof meetingDetails === 'string' ? meetingDetails : JSON.stringify(meetingDetails) } });
                  
          client.trackEvent({ name: "CallEnded_SendActionItems", properties: { status: "sending" } });
                  
          // get User and meeting details
          await GetUserInformationAndSendActionItems(
            resource, meetingDetails, onlineMeetingDetail, subscriptionId
          );
         
          console.log(">>> CallEnded processing complete");
        } catch (asyncErr) {
          console.error(">>> CallEnded async processing error:", asyncErr.message, asyncErr.stack);
          client.trackException({ exception: asyncErr, properties: { EventHandler: "CallEnded_AsyncError" } });
        }
      })();

      return;
    }
    else {
      // Non-CallEnded event (e.g. CallStarted) - acknowledge it
      console.log(">>> EventHandler: Ignoring event type:", responsePayload.eventType);
      res.send(200);
      return;
    }
  }
  catch (err) {
    console.error(">>> EventHandler FATAL ERROR:", err.message, err.stack);
    client.trackException({ exception: err, properties: { EventHandler: "FatalError" } });
    // Always return 200 to Graph to prevent infinite retries
    res.send(200);
    return;
  }
});

// This is for listening to all messages from the bot.
server.post("/api/messages", async (req, res) => { 
  // Route received a request to adapter for processing
    await adapter.process(req, res, async (context) => {
      if (context.activity.type === 'message') { 
        if(context.activity.text.indexOf('upcoming')>-1)
          { 
            const meetings = await serverAPI.getTodaysMeetingAgenda(req,context);
            // Your message handling logic goes here
            await context.sendActivity({ attachments: [meetings] });
          }       
      }
      else if (context.activity.type === 'invoke') {  
          
          let subscription = "";
          try
          {
            await context.sendActivity({
              type: 'invokeResponse',
              value: {
                  status: 200,
                  body: {
                      message: "action proceeded"
                  }
              }
            });   

            subscription = await serverAPI.createSubscription(context.activity.value.joinUrl, context.activity.from.aadObjectId , context.activity.conversation.id, context.activity.conversation.tenantId, context.activity.value.endTime,context.activity.value.meetingId);
          }
          catch(ex)
          {
            await context.sendActivity("subscription: "+ ex.message);
          }
          try
          {
            await context.sendActivity({
              type: 'invokeResponse',
              value: {
                  status: 200,
                  body: {
                      message: "action proceeded"
                  }
              }
            }); 

          const saving = await SaveUserAndMeetingDetailsForSubscription(context.activity.value.joinUrl, context.activity.from.aadObjectId, context.activity.conversation.id, subscription.split('|')[0], context.activity.conversation.tenantId);
            
            await context.sendActivity({
              type: 'invokeResponse',
              value: {
                  status: 200,
                  body: {
                      message: "action proceeded"
                  }
              }
            });  
          }
          catch(ex)
          {
            console.log(ex.message);
          }
         
          if(subscription.split('|').length>1)
          {
            await context.sendActivity({
              type: 'invokeResponse',
              value: {
                  status: 200,
                  body: {
                      message: subscription.split('|')[1]
                  }
              }
            });   
            
            await context.sendActivity(subscription.split('|')[1]);
          }
      }
      else
      {
        // Dispatch to application for routing
        await app.run(context);
      }      
    });
});

// Function to store all meeting and user information related to subscriptions.
async function SaveUserAndMeetingDetailsForSubscription(joinWebUrl, userId, conversationId, subscriptionId, tenantId)
{  
  try
  {
      let OnlineMeetingId = "";
      let UserInformation = "";

        try
        {
          // get meeting Id using Join Web URL 
          OnlineMeetingId = await serverAPI.getMeetingDetailsUsingSubscription(`/communications/onlineMeetings/?$filter=JoinWebUrl eq '${joinWebUrl}'`, userId, tenantId);    
        }
        catch(ex)
        {
          console.log (ex);
        }

        // Get User Information for saving
        UserInformation = await serverAPI.getUserInformation(userId, tenantId);
      
        // call function to save.
        let data = { onlineMeetingId: OnlineMeetingId.id, 
          conversationId: conversationId,
          subscriptionId: subscriptionId,
          userId: userId,
          displayName: UserInformation.displayName,
          mail: UserInformation.mail,
          givenName: UserInformation.givenName,
          surname: UserInformation.surname,
          userPrincipalName: UserInformation.userPrincipalName
        };

        await tableStorageService.storeData(config.partitionKey, uuidv4(), data);

        client.trackEvent({ name: "Database_Storing", properties: { getMeetingDetailsUsingSubscription: UserInformation } });
              
        return "inserted into database";
  }
  catch(ex)
  {
    client.trackException({ exception: ex, properties: { SaveUserAndMeetingDetailsForSubscription: "SaveUserAndMeetingDetailsForSubscription" } });
     return "saving = " + ex.message
  }  
}

// Function to retrieve user information from the database for sending action items.
async function GetUserInformationAndSendActionItems(onlineMeetingId, AIPrompt, onlineMeetingDetail, subscriptionId)
{
  try
  {
    // Example usage:
    tableStorageService.getData("","",subscriptionId)
    .then(async UserAndMeeting => {
        
        client.trackEvent({ name: "Database_sendActivity", properties: { users: UserAndMeeting } });
           
        // Handle UserAndMeeting data here
        console.log('Received User and Meeting:', UserAndMeeting);
        const c = await serverAPI.transcribeAndExtractUserActionItems(AIPrompt,UserAndMeeting, onlineMeetingDetail);
    })
  .catch(error => {
    client.trackException({ exception: error, properties: { getUserAndMeeting: "GetUserInformationAndSendActionItems" } });
    
      // Handle errors here
      console.error('Error in getUserAndMeeting:', error.message);
  });

  }
  catch(ex)
  {
    console.log(ex);
  }
}